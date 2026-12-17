"""全員分の一括処理: 依頼書を探す → 読む → 事業者コードを決める → 達人CSVを書く → 一覧と計画を出す。

out/依頼書一覧.csv   1人1行。物件数・金額・警告。まずこれを見る
out/plan.csv         画面入力(決算書)の対象と、繰り越し/新規の判定
out/import/<コード>_<フォルダ名>/*.CSV   達人に取り込むCSV(警告のない人だけ)
out/only_in_tatsujin.csv  達人にいるが今年の依頼書がない人
out/翌期繰越リスト.csv     達人で「翌期繰越」をする人(個人コード順)
out/事業者情報_新規追加.csv  達人にいない新規の人(事業者情報と同じ形。仮コード付き)
"""
from __future__ import annotations

from pathlib import Path

from .common import Config, norm_name, read_csv_auto, write_csv
from .irai import _s, find_irai_files, irai_year, pick_by_year, read_irai
from .genka import LIST_HEADER as GENKA_HEADER, plan_assets
from .jigyosha import Jigyosha
from .tatsujin import basic_blanks, nonlocal_donations, write_all

LIST_HEADER = ["フォルダ", "ファイル", "事業者コード", "コードの決め方", "氏名", "青白", "繰越有無", "物件数",
               "賃貸料", "礼金・更新料", "租税公課", "損害保険料", "修繕費", "借入金利子", "管理費", "交通費・雑費", "旅費交通費", "土地等の負債の利子",
               "CSV出力", "警告", "お知らせ", "依頼の種類"]
PLAN_HEADER = ["顧客コード", "氏名", "決算書キー", "繰越有無", "フォルダ", "ファイル", "依頼の種類", "提出用フォルダ",
               "基本情報の空欄", "印刷しない理由", "物件数"]


def _code_map(cfg: Config) -> dict[str, str]:
    p = cfg.settings["irai"].get("code_map")
    if not p or not cfg.path(p).exists():
        return {}
    return {r["フォルダ名"]: r["事業者コード"] for r in read_csv_auto(cfg.path(p)) if r.get("事業者コード")}


def run_batch(cfg: Config, only_folders: list[str] | None = None, year: int | None = None) -> dict:
    """only_folders: このフォルダ(個人名)だけ処理する(試し運転用)。year: 依頼書の年(省略時は設定の irai.year)。"""
    root = cfg.path(cfg.settings["irai"]["root"])
    year = year or cfg.settings["irai"].get("year")
    el = cfg.settings["existing_list"]
    db = Jigyosha(cfg.path(el["path"]), el.get("encoding", "auto"), str(el.get("code_prefix", "")))
    cmap = _code_map(cfg)
    gcfg = cfg.settings.get("genka", {})
    out_import = cfg.out_dir / "import"

    # 1回目: 全員を読んで、達人の事業者と照合する
    people = []      # (folder, path, it, Match) または (folder, path, None, エラー文)
    year_notes: dict[str, list[str]] = {}
    year_warns: dict[str, str] = {}
    ic = cfg.settings["irai"]
    groups: dict[str, str] = {}
    found = find_irai_files(root, only_folders, int(ic.get("person_depth", 1)), tuple(ic.get("exclude", []) or []), groups)

    def kind_of(folder: str) -> str:
        g = groups.get(folder, "")
        return next((k["kind"] for k in ic.get("kinds", []) or [] if k.get("match") and k["match"] in g), g)

    def submit_dir(folder: str) -> str:
        """PDFを置く所: 2026/<種類フォルダ>【提出用】/<個人名フォルダ>"""
        g = groups.get(folder)
        return str(root / f"{g}{ic.get('submit_suffix', '【提出用】')}" / folder) if g else ""

    for folder, files in found.items():
        files, note = pick_by_year(files, year)
        notes = year_notes.setdefault(folder, [note] if note else [])
        if len(files) == 1 and year and (y := irai_year(files[0])) and y != year:
            year_warns[folder] = f"依頼書が{y}年分(対象は{year}年分)。今年の依頼書がまだない?"
        if len(files) != 1:
            msg = "依頼書が見つからない" if not files else f"依頼書が{len(files)}個ある: " + " / ".join(f.name for f in files)
            people.append((folder, None, None, msg))
            continue
        try:
            it = read_irai(files[0], folder)
        except Exception as e:  # 壊れたファイル・ひな形違い
            people.append((folder, files[0], None, f"読めない: {e}"))
            continue
        people.append((folder, files[0], it, db.match(it, cmap.get(folder, ""))))

    # 新規の人に仮コードを振る(フォルダ名の順)
    new_people = [m for _, _, it, m in people if it is not None and m.how == "新規"]
    for m, code in zip(new_people, db.next_codes(len(new_people))):
        m.code, m.how = code, "新規(仮コード)"

    # 2回目: CSV・一覧を書く
    lst, plan, genka_list, new_rows = [], [], [], []
    blanks: dict[str, str] = {}      # 基本情報で空の項目(ある人は基本情報のインポートをしない)
    no_print: dict[str, list[str]] = {}   # 印刷しないで要確認に出す理由
    seen: dict[str, str] = {}
    for folder, path, it, m in people:
        if it is None:
            lst.append([folder, path.name if path else "", "", "", "", "", "", "", *[""] * 10, "なし", m, "",
                        kind_of(folder)])
            continue
        warns = list(it.warnings) + m.warns + ([year_warns[folder]] if folder in year_warns else [])
        sei = norm_name(_s(it.basic.get("姓")))
        if sei and sei not in norm_name(folder) and sei not in norm_name(path.stem):
            m.infos.append(f"フォルダ名と依頼書の氏名({it.name})が違う。別の人の依頼書が入っていないか確認")
        code = m.code
        if code and code in seen:
            warns.append(f"事業者コード {code} が「{seen[code]}」と重複")
        if code:
            seen.setdefault(code, folder)
        carry = "あり" if code in db.by_code else "なし"
        k = it.kessan_values()
        wrote = "なし"
        if not warns and code:
            try:
                bl = basic_blanks(it, db.by_code.get(code))
                blanks[code] = "・".join(bl)
                write_all(it, code, out_import, db.by_code.get(code), basic=not bl)
                if bl:
                    m.infos.append("【要確認】基本情報で空の項目: " + "・".join(bl)
                                   + "。基本情報のインポートはしない(取り込むとエラーで止まる・達人の値が消えるため)")
                    no_print.setdefault(code, []).append("基本情報で空の項目: " + "・".join(bl))
                if (nd := nonlocal_donations(it)):
                    msg = "自治体でない寄付先: " + "・".join(nd) + "(寄付金控除の区分を確認)"
                    m.infos.append("【要確認】" + msg + "。印刷はしない")
                    no_print.setdefault(code, []).append(msg)
                wrote = "あり"
                if carry == "なし":
                    new_rows.append(db.new_row(it, code))
            except UnicodeEncodeError as e:
                warns.append(f"Shift_JISで書けない文字 '{e.object[e.start:e.end]}'(外字・機種依存文字)")
        elif not code:
            warns.append("事業者コードが決まらないためCSVを出していない")
        if gcfg:
            _, report = plan_assets(it, gcfg, new_person=(carry == "なし"))
            genka_list.extend(report)
            bad = [f"{r[1]}({r[-1]})" for r in report if r[-1]]
            # 事業専用割合は画面に入れない(100%のまま)ので、100%でない資産は手で直す
            bad += [f"{r[1]}(事業専用割合{r[11]}%を手で入れる)" for r in report if not r[-1] and r[11] not in ("", "100")]
            if bad and code:
                # 計算できない・昔に取得などの資産は画面に入れないので、印刷せず要確認に出す
                no_print.setdefault(code, []).append("減価償却の資産を確認: " + "・".join(bad))
        lst.append([folder, path.name, code, m.how, it.name, "青色" if it.is_blue else "白色", carry, len(it.bukken),
                    k["賃貸料"], k["礼金・権利金・更新料"], k["租税公課"], k["損害保険料"], k["修繕費"],
                    k["借入金利子"], k["管理費"], k["交通費・雑費"], k["旅費交通費"], k["土地等を取得するための負債の利子"], wrote, " / ".join(warns),
                    " / ".join(year_notes.get(folder, []) + it.infos + m.infos), kind_of(folder)])
        if code and not warns and it.bukken:
            plan.append([code, it.name, "blue" if it.is_blue else "shushi", carry, folder, str(path),
                         kind_of(folder), submit_dir(folder), blanks.get(code, ""),
                         " / ".join(no_print.get(code, [])), len(it.bukken)])

    # 翌期繰越する人: 今年の依頼書があって、達人に前の年のデータがある人(個人コード順。達人の一覧と同じ並び)
    kuri = sorted({(r[2], r[4], r[5]) for r in lst if r[2] and r[6] == "あり"})
    write_csv(cfg, "翌期繰越リスト.csv", ["個人コード", "氏名", "青白"], [list(k) for k in kuri])
    only = [[c, r.get("事業者名", "")] for c, r in db.by_code.items() if c not in seen]
    write_csv(cfg, "依頼書一覧.csv", LIST_HEADER, lst)
    write_csv(cfg, "plan.csv", PLAN_HEADER, plan)
    write_csv(cfg, "only_in_tatsujin.csv", ["事業者コード", "事業者名"], only)
    write_csv(cfg, "減価償却_新規物件一覧.csv", GENKA_HEADER, genka_list)
    if new_rows and db.header:
        db.write_new(cfg.out_dir / "事業者情報_新規追加.csv", new_rows)
    return {"フォルダ数": len(lst), "CSV出力": sum(1 for r in lst if r[LIST_HEADER.index("CSV出力")] == "あり"),
            "要確認": sum(1 for r in lst if r[LIST_HEADER.index("警告")]),
            "雑費の科目を確認する人": sum(1 for r in lst if "交通費以外の雑費" in r[LIST_HEADER.index("お知らせ")]), "画面入力の対象": len(plan),
            "達人にいて今年依頼のない人": len(only), "翌期繰越する人": len(kuri), "新規の人": len(new_rows),
            "新規物件の資産": len(genka_list)}
