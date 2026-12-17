"""決算書の画面入力(所得税の達人)。

1人ずつ: 事前チェック → 画面を開く(繰越=既存を開く / 新規=枠を作る) → Tabで項目を移動しながら入力
        → 画面の合計とExcelを突き合わせ → 保存 → ログに記録
既定では1人でもエラーが出たら全体を止める(--keep-going で次の人へ進む)。
完了した人はログに残るので、もう一度実行すると続きから再開する。
"""
from __future__ import annotations

import time
from dataclasses import dataclass, field

from pathlib import Path

from .common import CLEAR, KEEP, Config, DataError, read_csv_auto, resolve, to_yen
from .irai import read_irai
from .drivers import Abort, client_path
from .progress import Progress


@dataclass
class RunOptions:
    only: set[str] | None = None      # この顧客コードだけ
    kind: str | None = None           # blue / shushi だけ
    carry: str | None = None          # あり / なし だけ
    limit: int | None = None          # 何人まで(試運転用)
    keep_going: bool = False
    skip_save: bool = False           # 入力だけして保存しない(画面確認用)
    retry: set[str] = field(default_factory=set)
    progress_file: str = "progress.jsonl"  # 入力途中で止まった人を、画面を確認したうえでやり直す


@dataclass
class RunResult:
    done: list[str] = field(default_factory=list)
    unverified: list[str] = field(default_factory=list)
    failed: list[tuple[str, str]] = field(default_factory=list)
    skipped_done: int = 0
    aborted: str | None = None


PROFIT = object()   # 所得がプラスのときだけ押す欄の印
READ = "<画面の値を読む>"


def income_before_land(form: dict, row: dict, reads: dict) -> int | None:
    """所得金額(青色申告特別控除・専従者給与の前)を、依頼書の値と画面から読んだ値で計算する。
    読めなかった値があれば None。土地等の負債の利子は、これがマイナスのときだけ入れる。"""
    lc = form.get("loss_check")
    if not lc:
        return None
    if lc.get("direct") and reads.get(lc["direct"]) is not None:
        return reads[lc["direct"]]   # 画面の所得金額の欄を読めたら、それを使う(達人の計算そのもの)
    val = lambda k: to_yen(row[k]) if _nonzero(row.get(k)) else 0
    total = sum(val(k) for k in lc.get("income", [])) - sum(val(k) for k in lc.get("expenses", []))
    for k in lc.get("read", []):
        if reads.get(k) is None:
            return None
        total -= reads[k]
    return total


def _read_yen(text) -> int | None:
    """画面から写した金額。空なら0、読めなければ None。"""
    if text is None:
        return None
    t = str(text).replace(",", "").replace("円", "").replace("△", "-").replace("▲", "-").strip()
    if t == "":
        return 0
    try:
        return int(round(float(t)))
    except ValueError:
        return None


def _nonzero(v) -> bool:
    if v is None or (isinstance(v, str) and v.strip() in ("", "0", "-")):
        return False
    try:
        return float(str(v).replace(",", "")) != 0
    except ValueError:
        return True


def precheck(cfg: Config, form: dict, row: dict, carry: bool) -> list[tuple[dict, object]]:
    """入力値を全部先に解決し、Excel内の計算を確かめる。だめなら DataError(画面には触らない)。"""
    vals = []
    errs = []
    for f in form["fields"]:
        if "read" in f:   # 画面の値を読む欄(減価償却費など)。入力はしない
            vals.append((f, READ))
            continue
        if f.get("when_profit"):   # 所得がプラスのときだけ steps を押す欄(青色申告特別控除額)
            vals.append((f, PROFIT))
            continue
        if "text" in f:   # 科目名など決まった文字(金額があるときだけ)。金額がなければ Insert で消す(前年の科目を残さない)
            dep = f.get("only_if")
            vals.append((f, f["text"] if not dep or _nonzero(row.get(dep)) else CLEAR))
            continue
        if not _nonzero(row.get(f["from"])):
            # 決算書の金額は毎年依頼書から作り直すので、金額のない欄(0円・空欄)は Insert で消す。
            # 繰り越しの人でも去年の金額を残さない(2026-12-16 決定)
            vals.append((f, CLEAR))
            continue
        try:
            vals.append((f, resolve(cfg, row, f["from"], "yen", carry, f.get("on_blank"))))
        except DataError as e:
            errs.append(str(e))
    # 科目名を消す行は、金額も消す(科目のない金額を残さない)
    cleared = {f.get("only_if") for f, v in vals if "text" in f and v == CLEAR}
    vals = [(f, CLEAR if f.get("from") in cleared and v in (None, KEEP) else v) for f, v in vals]
    cs = form.get("check_sum")
    if cs and not errs:
        try:
            num = lambda c: 0 if row.get(c) in (None, "") or str(row.get(c)).strip() in ("-",) else to_yen(row[c])
            calc = sum(num(c) for c in cs.get("plus", [])) - sum(num(c) for c in cs.get("minus", []))
            want = num(cs["equals"])
            if calc != want:
                errs.append(f"Excel内の計算が合わない: 計算={calc:,} / {cs['equals']}={want:,}")
        except DataError as e:
            errs.append(f"検算できない: {e}")
    if errs:
        raise DataError(" / ".join(errs))
    return vals


def run_steps(driver, steps: list[dict], ctx: dict):
    for s in steps or []:
        if "keys" in s:
            for _ in range(int(s.get("repeat", 1))):   # repeat: 同じキーを1回ずつ間をあけて押す
                driver.keys(s["keys"])
        elif "wait_gone" in s:
            # その名前の画面(確認メッセージなど)が前から消えるまで待つ
            end = time.time() + float(s.get("timeout", 20))
            while driver.is_shown(s["wait_gone"]):
                if time.time() > end:
                    raise Abort(f"「{s['wait_gone']}」のメッセージが閉じないので止めました")
        elif "ok_until" in s:
            # 確認メッセージ(ok_title)が出たら keys で閉じる。ok_until の画面に戻ったら終わり
            n = 0
            while True:
                driver.wait_title([s["ok_until"], s["ok_title"]], timeout=float(s.get("timeout", 60)))
                if not driver.title_is(s["ok_title"]):
                    break
                n += 1
                if n > int(s.get("max", 3)):
                    raise Abort(f"確認メッセージが{n}回出たので止めました(エラーの可能性)。画面を見てください")
                driver.keys(s["keys"])
                driver.wait(2.0)   # 閉じたメッセージを次のメッセージと取り違えないように
        elif "when" in s:
            # ctx の値があるときだけ steps、ないときは else(例: 基本情報CSVがある人だけ基本情報のインポート)
            run_steps(driver, s["steps"] if ctx.get(s["when"]) else s.get("else", []), ctx)
        elif "paste" in s:             # クリップボードから貼り付け(数字も。日本語入力がオンでも全角にならない)
            driver.paste(str(s["paste"]).format(**ctx))
        elif "type" in s:
            text = s["type"].format(**ctx)
            if "{import_dir}" in s["type"] and not ctx.get("import_dir"):
                raise Abort(f"{ctx.get('id')}: 取り込み用のフォルダ(out/import/{ctx.get('id')}_…)がありません。先に batch を動かしてください")
            driver.type(text)
        elif "stop" in s:              # ここで止める(まだ操作が決まっていないところ)
            driver.stop(s["stop"].format(**ctx))
        elif "wait" in s:
            driver.wait(float(s["wait"]))
        elif "expect_title" in s:
            driver.expect_title(s["expect_title"].format(**ctx))
        elif "save_pdf" in s:          # PDFの保存画面にファイル名を入れて保存
            if not ctx.get("pdf_dir"):
                raise Abort("PDFの置き場所(提出用フォルダ)が決まっていません")
            driver.save_pdf(Path(ctx["pdf_dir"]) / s["save_pdf"].format(**ctx), s.get("dialog_title", "印刷結果を名前を付けて保存"))
        elif "wait_stable" in s:       # その画面が前にあって、上に何も出ていない状態が続くまで待つ
            driver.wait_stable(s["wait_stable"], float(s.get("seconds", 3)), float(s.get("timeout", 120)),
                               s.get("blockers", []))
        elif "front_app" in s:         # 達人の本体の画面を前に出す(ファイルメニューを使うとき)
            driver.front_app()
        elif "click_title" in s:       # 画面のタイトルの帯をクリックして、キーが届くようにする
            driver.click_title()
        elif "click" in s:             # 前面の画面の左上からの位置をクリック(画面の大きさが違えば止める)
            driver.click(*s["click"], size=s.get("size"))
        elif "split_pdf" in s:         # PDFを1ページずつのファイルに分ける
            d = Path(ctx["pdf_dir"])
            driver.split_pdf(d / s["split_pdf"].format(**ctx), [d / n.format(**ctx) for n in s["pages"]],
                             bool(s.get("delete_src")))
        elif "rest_pdf" in s:          # 先頭のページを除いた残り(別紙)があれば保存
            d = Path(ctx["pdf_dir"])
            driver.rest_pdf(d / s["rest_pdf"].format(**ctx), int(s["skip"]), d / s["to"].format(**ctx),
                            bool(s.get("delete_src")))
        elif "steps" in s:             # 共通の手順をまとめて呼ぶ
            run_steps(driver, s["steps"], ctx)
        elif "wait_title" in s:
            driver.wait_title(s["wait_title"], float(s.get("timeout", 10)), bool(s.get("exact")))
        elif "if_title" in s:          # その画面が出ているときだけ押す(確認のメッセージなど)
            if driver.title_is(s["if_title"]):
                driver.keys(s["then_keys"])
                if s.get("abort"):         # 押したあと止める(出てはいけない画面のとき)
                    raise Abort(s["abort"].format(**ctx))
        else:
            raise ValueError(f"不明な操作: {s}")


def import_dir_of(cfg: Config, pid: str) -> str:
    """batch が出した取り込み用CSVのフォルダ(out/import/<コード>_<名前>)。Citrix側の名前で返す。"""
    hits = sorted((cfg.out_dir / "import").glob(f"{pid}_*"))
    return client_path(hits[0].resolve()) if hits else ""


UNPRINTED = "要確認_印刷していない人.csv"
UNPRINTED_HEADER = ["日時", "顧客コード", "氏名", "依頼の種類", "理由", "印刷用フォルダ"]


def note_unprinted(cfg: Config, pid: str, name: str, kind: str, blank: str, pdf_dir: str):
    """基本情報が足りなくて印刷しなかった人を out/要確認_印刷していない人.csv にまとめる(同じ人は上書き)。"""
    import csv
    import datetime as dt
    path = cfg.out_dir / UNPRINTED
    rows = []
    if path.exists():
        with open(path, encoding="utf-8-sig", newline="") as f:
            rows = [r for r in csv.reader(f)][1:]
    rows = [r for r in rows if r and r[1] != pid]
    rows.append([dt.datetime.now().strftime("%Y-%m-%d %H:%M"), pid, name, kind,
                 f"{blank}(印刷していない)", pdf_dir])
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, lineterminator="\r\n")
        w.writerow(UNPRINTED_HEADER)
        w.writerows(rows)


def input_person(cfg: Config, driver, form: dict, vals, row: dict, pid: str, name: str, carry: bool,
                 opts: RunOptions, tables=(), kind: str = "", pdf_dir: str = "", no_print: str = "",
                 assets=(), n_bukken: int = 0) -> str:
    app = cfg.kessan["app"]
    ctx = {"id": pid, "name": name.replace("\u3000", "").replace(" ", ""),
           "import_dir": import_dir_of(cfg, pid)}
    # 基本情報CSVがある人だけ基本情報のインポートをする(空の項目がある人は batch が作らない)
    hits = sorted((cfg.out_dir / "import").glob(f"{pid}_*/{pid}_基本情報.CSV"))
    ctx["basic_file"] = f"{ctx['import_dir']}\\{pid}_基本情報.CSV" if ctx["import_dir"] and hits else ""
    run_steps(driver, form["open_existing"] if carry else form["create_new"], ctx)
    if assets and form.get("assets"):
        # 新規物件の減価償却資産(1ページ目の減価償却費を読む前に入れる)
        input_assets(driver, form["assets"], ctx, assets)
    if form.get("tables_first"):
        # 内訳の表(借入金利子・修繕費)を先に入れて、1ページ目の⑨借入金利子・修繕費を先に決める
        input_tables(cfg, driver, tables, ctx)
        run_steps(driver, form.get("back_to_page1"), ctx)
    run_steps(driver, form.get("goto_form"), ctx)
    reads: dict = {}
    extra_no_print: list[str] = []
    for f, v in vals:
        for _ in range(int(f.get("tabs_before", 1))):
            driver.keys(app.get("next_key", "{TAB}"))   # 次の欄へ(達人の決算書は Enter)
        if v == READ:   # その欄の値を Ctrl+C で写して読む
            got = driver.copy_value()
            reads[f["read"]] = _read_yen(got)
            driver.note(f"欄 {f['name']}: 読んだ値 {reads[f['read']]}")
            continue
        if v is PROFIT:
            # ⑲(差引金額)がプラスの人だけ、青色申告特別控除額(10万円)を入れる。⑲ = 収入 − 経費 − 減価償却費
            inc = income_before_land(form, row, reads)
            driver.note(f"所得金額(計算) {inc} → 青色申告特別控除額 {'入れる' if inc and inc > 0 else '入れない'}")
            if inc is None:
                driver.stop(f"{pid}: 所得金額を計算できない(画面の値を読めなかった)ので、青色申告特別控除額の前で止めます")
            elif inc > 0:
                run_steps(driver, f["steps"], ctx)
                if n_bukken >= int(f.get("check_bukken", 8)):
                    extra_no_print.append(f"物件が{n_bukken}件で所得がプラス(青色申告特別控除額は10万円で入れた。65万円にできるか確認)")
            continue
        if f.get("when_loss"):
            lc = form.get("loss_check") or {}
            parts = ", ".join(f"{k}={row.get(k) or 0}" for k in lc.get("income", []) + lc.get("expenses", []))
            driver.note(f"土地等の利子(依頼書から)={row.get(f['from']) or 0} / {parts} / 画面から={reads}")
        if f.get("when_loss") and v not in (None, KEEP, CLEAR):
            inc = income_before_land(form, row, reads)
            if inc is None:
                driver.stop(f"{pid}: 所得金額を計算できない(画面の値を読めなかった)ので、土地等の負債の利子の前で止めます")
            elif inc >= 0:
                v = CLEAR   # 所得がマイナスでなければ入れない(前年の値も消す)
            driver.note(f"所得金額(計算) {inc}")
        driver.note(f"欄 {f['name']}: " + ("残す" if v in (None, KEEP) else "消す" if v == CLEAR else "入力"))
        if v is None or v == KEEP:
            continue  # 何も押さない=画面の値をそのまま残す
        _press(driver, app["select_existing_keys"])
        if v == CLEAR:
            _press(driver, app.get("clear_keys"))
        else:
            driver.type(str(v))
        driver.wait(app.get("after_type_wait", 0))
    if not form.get("tables_first"):
        input_tables(cfg, driver, tables, ctx)

    status = "unverified"
    total = form.get("total") or {}
    shown = driver.read_control(total.get("control"), pid)
    if shown is not None:
        want = to_yen(row.get(total["excel"]))
        got = to_yen(shown)
        if got != want:
            raise DataError(f"画面の合計 {got:,} ≠ Excel {want:,}(保存していません)")
        status = "done"
    if not opts.skip_save:
        run_steps(driver, form.get("save"), ctx)
        no_print = " / ".join(x for x in [no_print, *extra_no_print] if x)
        if no_print:
            # 基本情報が足りない・自治体でない寄付先がある人など: 印刷はしない。印刷用のフォルダだけ作って、
            # 要確認の一覧に書く。ステータスは付けない
            if pdf_dir:
                Path(pdf_dir).mkdir(parents=True, exist_ok=True)
            note_unprinted(cfg, pid, name, kind, no_print, pdf_dir)
            close = (app.get("close_data") or {}).get("要確認")
        else:
            steps = (form.get("print") or {}).get(kind)   # 依頼の種類ごとの印刷手順(なければ印刷しない)
            if steps:
                run_steps(driver, steps, {**ctx, "pdf_dir": pdf_dir})
            # データを閉じる(ステータスを付けて保存)。依頼の種類でステータスが違う
            close = (app.get("close_data") or {}).get(kind)
        if close:
            run_steps(driver, close, ctx)
    return status if not opts.skip_save else "entered_not_saved"


def load_plan(cfg: Config) -> list[dict]:
    path = cfg.out_dir / "plan.csv"
    if not path.exists():
        raise DataError("out/plan.csv がありません。先に batch を実行してください")
    return read_csv_auto(path, "utf-8-sig")


def person_values(path: str) -> tuple[dict, dict]:
    """依頼書から決算書の金額と内訳の表を取る。0円は「空欄」とみなす(繰越の人は前年の値を残す)。"""
    it = read_irai(Path(path))
    if it.warnings:
        raise DataError("依頼書に警告あり: " + " / ".join(it.warnings))
    return {k: (v if v else None) for k, v in it.kessan_values().items()}, it.kessan_tables()


def precheck_tables(form: dict, tables: dict, carry: bool) -> list[tuple[dict, list | None]]:
    """内訳の表: 行数が画面の行数に収まるか。繰越で明細なしなら表に触らない(前年を残す)。"""
    out = []
    for t in form.get("tables") or []:
        rows = tables.get(t["data"], [])
        if len(rows) > t["max_rows"]:
            raise DataError(f"{t['name']}: {len(rows)}行あるが画面は{t['max_rows']}行まで(まとめ方を決める必要あり)")
        out.append((t, None if (carry and not rows) else rows))
    return out


def fmt_cell(v, col: dict) -> str:
    if v is None or v == "":
        return ""
    if col.get("date") and hasattr(v, "year"):
        y = v.year - 2018 if v.year >= 2019 else v.year
        return col["date"].format(y=y, m=v.month, d=v.day)
    return str(v)


def _as_date(v):
    """日付の値。Excelの日付ならそのまま、「2026/3/15」「2026年3月15日」のような文字なら日付にする。"""
    if hasattr(v, "year") or not isinstance(v, str):
        return v
    import datetime
    import re
    import unicodedata
    m = re.search(r"(\d{4})\s*[/\-.年]\s*(\d{1,2})\s*[/\-.月]\s*(\d{1,2})", unicodedata.normalize("NFKC", v))
    if m:
        try:
            return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            pass
    return v


def _press(driver, keys):
    """キー(1つの文字列、または並べたもの)を順に押す。空なら何もしない。"""
    for k in ([keys] if isinstance(keys, str) else keys or []):
        if k:
            driver.keys(k)


def load_assets(cfg: Config) -> dict[str, list[dict]]:
    """batch が出した 減価償却_新規物件一覧.csv を、フォルダ(人)ごとに。警告のある行(計算できない・昔に取得)は入れない。"""
    path = cfg.out_dir / "減価償却_新規物件一覧.csv"
    out: dict[str, list[dict]] = {}
    if not path.exists():
        return out
    for r in read_csv_auto(path, "utf-8-sig"):
        if not r.get("警告") and r.get("取得価額"):
            out.setdefault(r["フォルダ"], []).append(r)
    return out


def asset_ctx(a: dict) -> dict:
    y, m = (int(x) for x in a["取得年月"].split("-")[:2])
    return {"asset": a["資産の名称"], "qty": a["数量"], "unit": a["単位"],
            "y": y - 2018 if y >= 2019 else y, "m": m, "cost": a["取得価額"], "life": a["耐用年数"]}


def input_assets(driver, conf: dict, ctx: dict, assets: list[dict]):
    """減価償却費の計算の表に、新規の資産を入れる。前からある資産は上書きしない:
    今いる行(水色)に字があるか画面のキャプチャで見て、空の行が見つかるまで Enter で下の行へ。
    空の行でスペース →「減価償却資産の登録」に入れて Ctrl+Enter → 字が入ったのを確かめて次の行へ。"""
    run_steps(driver, conf.get("goto"), ctx)
    row, max_rows = 0, int(conf.get("max_rows", 15))
    for a in assets:
        while True:
            empty = driver.row_empty()
            if empty is None:
                raise Abort(f"{ctx['id']}: 減価償却の表で今いる行(水色)が見つかりません。画面を見てください")
            if empty:
                break
            row += 1
            if row >= max_rows:
                raise Abort(f"{ctx['id']}: 減価償却の表に空の行がありません({max_rows}行)")
            run_steps(driver, conf.get("next_row"), ctx)
        method = "一括" if "一括" in a.get("償却方法", "") else "定額"
        run_steps(driver, conf["dialog"][method], {**ctx, **asset_ctx(a)})
        if driver.row_empty() is not False:
            raise Abort(f"{ctx['id']}: 資産「{a['資産の名称']}」を入れたあと、表の行に字が見えません。画面を見てください")
        row += 1
        run_steps(driver, conf.get("next_row"), ctx)
    run_steps(driver, conf.get("back"), ctx)


def input_tables(cfg: Config, driver, tables, ctx: dict):
    """内訳の表を1行ずつ入れる。各欄は「消すキー(Insert)→ 入力」。データのない行も消す(前年の行を残さない)。
    columns の move: その欄へ移るキー(なければ next_key を tabs_before 回)。after: 入力したあとに押すキー。
    next_row: 次の行の最初の欄へ移る手順(steps と同じ書き方)。"""
    app = cfg.kessan["app"]
    for t, rows in tables:
        if rows is None:
            continue
        run_steps(driver, t.get("goto"), ctx)
        for i in range(t["max_rows"]):
            data = rows[i] if i < len(rows) else None
            if i > 0 and "next_row" in t:
                run_steps(driver, t["next_row"], ctx)
            for j, col in enumerate(t["columns"]):
                if i > 0 and j == 0 and "next_row" in t:
                    pass
                elif "move" in col:
                    _press(driver, col["move"])
                else:
                    n = t.get("row_tabs", 1) if (i > 0 and j == 0) else col.get("tabs_before", 1)
                    for _ in range(int(n)):
                        driver.keys(t.get("next_key", app.get("next_key", "{TAB}")))
                _press(driver, app["select_existing_keys"])
                raw = _as_date(data.get(col["from"])) if data and col.get("date") else (
                    data.get(col["from"]) if data else None)
                v = fmt_cell(raw, col) if data else ""
                if v and col.get("date_steps") and hasattr(raw, "year"):
                    # 日付は「年月日」の小さい画面で入れる(令和を選んで 年・月・日)
                    y = raw.year - 2018 if raw.year >= 2019 else raw.year
                    run_steps(driver, col["date_steps"], {**ctx, "y": y, "m": raw.month, "d": raw.day})
                elif v and col.get("date_steps"):
                    driver.stop(f"{ctx.get('id')}: {t['name']}の{col['from']}「{v}」を日付として読めないので止めます")
                elif v:
                    driver.type(v)
                else:
                    _press(driver, app.get("clear_keys"))
                _press(driver, col.get("after"))
            driver.wait(app.get("after_type_wait", 0))


def run(cfg: Config, driver, opts: RunOptions) -> RunResult:
    prog = Progress(cfg.out_dir / opts.progress_file)
    assets_by_folder = load_assets(cfg)
    res = RunResult()
    targets = [r for r in load_plan(cfg) if r["決算書キー"]]
    if opts.only:
        targets = [r for r in targets if r["顧客コード"] in opts.only]
    if opts.kind:
        targets = [r for r in targets if r["決算書キー"] == opts.kind]
    if opts.carry:
        targets = [r for r in targets if r["繰越有無"] == opts.carry]

    launch = cfg.kessan["app"].get("launch")
    launched = launch is None
    count = 0
    for r in targets:
        pid, name = r["顧客コード"], r["氏名"]
        if prog.is_done(pid):
            res.skipped_done += 1
            continue
        if prog.touched_unfinished(pid) and pid not in opts.retry:
            res.aborted = (f"{pid}: 前回、入力の途中で止まっています(状態: {prog.last[pid]['status']})。"
                           f"達人の画面でこの人の状態を確認し、--retry {pid} を付けて再実行してください"
                           "(新規の人は枠が作られている可能性があります)")
            break
        if opts.limit is not None and count >= opts.limit:
            break
        if opts.skip_save and count >= 1:
            break   # 保存しない運転は1人だけ(保存していない画面のまま次の人を開かない)
        count += 1
        carry = r["繰越有無"] == "あり"
        form = cfg.kessan[r["決算書キー"]]
        t0 = time.time()
        try:
            row, tdata = person_values(r["ファイル"])
            vals = precheck(cfg, form, row, carry)
            tables = precheck_tables(form, tdata, carry)
        except DataError as e:
            prog.record(pid, "skipped_precheck", name=name, error=str(e))
            res.failed.append((pid, f"事前チェック: {e}"))
            if not opts.keep_going:
                res.aborted = f"{pid}: 事前チェックで停止 → {e}"
                break
            continue  # 画面に触っていないので、次の人に進んでも安全
        if not launched:   # 入力できる最初の人の直前に、達人を開く(開いていれば前面に出す)
            try:
                if driver.ensure_app(launch):
                    run_steps(driver, launch.get("after_launch"), {"id": "", "name": ""})
                launched = True
            except Abort as e:
                res.aborted = f"達人を開けませんでした → {e}"
                break
        try:
            status = input_person(cfg, driver, form, vals, row, pid, name, carry, opts, tables,
                                  r.get("依頼の種類", ""), r.get("提出用フォルダ", ""), r.get("印刷しない理由", ""),
                                  assets_by_folder.get(r.get("フォルダ", ""), []), int(r.get("物件数") or 0))
            prog.record(pid, status, name=name, kind=r["決算書キー"], carry=r["繰越有無"],
                        seconds=round(time.time() - t0, 1))
            (res.done if status == "done" else res.unverified).append(pid)
        except Abort as e:
            prog.record(pid, "aborted", name=name, error=str(e))
            res.aborted = f"{pid}: {e}"
            break
        except Exception as e:  # 画面入力の途中で失敗 → 画面の状態が不明なので必ず止める
            shot = cfg.out_dir / f"error_{pid}.png"
            driver.screenshot(shot)
            prog.record(pid, "error", name=name, error=f"{type(e).__name__}: {e}")
            res.failed.append((pid, str(e)))
            res.aborted = f"{pid}: 入力中にエラー → {e}(画面を確認してから再実行)"
            break
    return res
