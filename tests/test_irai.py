"""架空の依頼書で、読み取り → 取りこぼし確認 → 達人CSV → 画面入力(練習運転)を確かめる。"""
import re
import csv
import io
import shutil
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT), str(ROOT / "tools")]

from make_dummy_irai import make_one  # noqa: E402

from jrd.batch import run_batch  # noqa: E402
from jrd.common import Config, KEEP, resolve, to_yen  # noqa: E402
from jrd.drivers import Abort, DryRunDriver  # noqa: E402
from jrd.gui_input import RunOptions, run  # noqa: E402
from jrd.irai import find_irai_files, read_irai, wareki  # noqa: E402


def edit(path, sheet, **cells):
    wb = load_workbook(path)
    for k, v in cells.items():
        wb[sheet][k] = v
    wb.save(path)


@pytest.fixture
def one(tmp_path):
    p = tmp_path / "依頼書.xlsx"
    exp = make_one(p, n_bukken=2)
    return p, exp


# ------------------------------------------------------------ 読み取り

def test_values_match(one):
    p, exp = one
    it = read_irai(p)
    k = it.kessan_values()
    assert it.warnings == []
    assert k["賃貸料"] == exp["rent"] and k["礼金・権利金・更新料"] == exp["reikin"]
    assert k["租税公課"] == exp["tax"] and k["損害保険料"] == exp["ins"]
    assert k["管理費"] == exp["kanri"]            # 「賃料にて相殺済」は0円扱い
    assert k["借入金利子"] == exp["interest"]
    # 青色: 交通費(1,200)は旅費交通費に分ける
    assert k["修繕費"] == exp["repair"] and k["交通費・雑費"] == exp["misc"] - 1_200 and k["旅費交通費"] == 1_200
    assert any("交通費以外の雑費" in x for x in it.infos)   # 雑費(書籍)の明細あり → 要確認
    assert k["土地等を取得するための負債の利子"] == round(exp["interest"] * 0.3)
    assert it.is_blue and len(it.bukken) == 2 and len(it.family) == 2 and len(it.donations) == 1


def test_extra_bukken_beyond_10_is_warned(one):
    p, _ = one
    edit(p, "収支内訳書作成依頼", B25="物件11", D25="架空県", F25=999)   # 枠の外に11件目
    w = read_irai(p).warnings
    assert any("確認用に載っていない" in x and "D25" in x for x in w)


def test_row_below_total_is_warned(one):
    p, _ = one
    edit(p, "収支内訳書作成依頼", H199=5000)             # 雑費の合計の下に勝手に追加
    w = read_irai(p).warnings
    assert any("合計の下" in x for x in w)
    assert any("交通費・雑費" in x and "≠" in x for x in w)


def test_total_formula_not_covering_rows(one):
    p, _ = one
    edit(p, "収支内訳書作成依頼", E100="=SUM(E90:E91)", E95=10000)  # 合計の範囲が明細を全部含んでいない
    assert any("内装・修繕費" in x for x in read_irai(p).warnings)


def test_loans_beyond_slot6_are_counted(one):
    """確認用の借入金合計 SUM(F42:F47) は物件6までしか足していない。こちらは全枠を足す。"""
    p, exp = one
    edit(p, "収支内訳書作成依頼", C81="架空マンション1100", G81=50_000)  # 9枠目
    assert read_irai(p).kessan_values()["借入金利子"] == exp["interest"] + 50_000


def test_wareki():
    import datetime as dt
    assert wareki(dt.date(1950, 7, 1)) == "昭和25年7月1日"
    assert wareki(dt.date(2019, 5, 1)) == "令和1年5月1日"
    assert wareki(dt.date(2019, 4, 30)) == "平成31年4月30日"


@pytest.mark.parametrize("v,want", [(1000, 1000), ("1,000", 1000), ("１，０００円", 1000), ("△500", -500)])
def test_to_yen(v, want):
    assert to_yen(v) == want


# ------------------------------------------------------------ 一括処理

@pytest.fixture
def cfg(tmp_path):
    shutil.copytree(ROOT / "config", tmp_path / "config")
    root = tmp_path / "data" / "依頼書"
    names = ["2025依頼書.xlsx", "記入済み.xlsx", "最終版(2).xlsx", "コピー.xlsx"]
    for i in range(4):
        make_one(root / f"架空 太郎{i + 1}" / names[i], seed=i, blue=i % 2 == 0, n_bukken=1 + i % 3, mei=f"太郎{i + 1}")
    write_db(tmp_path / "data" / "事業者情報.csv", [
        ("5000000001", "架空　太郎1", "カクウ　タロウ", "19800505", "青色"),
        ("5000000003", "架空太郎3", "カクウ　タロウ", "19800505", "白色"),   # 青白が依頼書(青色)と違う
        ("5000000007", "別人　次郎", "ベツジン　ジロウ", "19700101", "白色")])
    (tmp_path / "data" / "顧客コード対応.csv").write_text("フォルダ名,事業者コード\n架空 太郎2,5000000002\n",
                                                        encoding="utf-8")
    c = Config.load(tmp_path / "config", tmp_path)
    c.settings["irai"]["year"] = 2025          # 架空の依頼書は2025年分
    c.settings["irai"]["root"] = "data/依頼書"   # テストは架空の依頼書の置き場所
    c.settings["irai"]["person_depth"] = 1
    return c


DB_HEADER = ["事業者コード", "事業者名フリガナ", "事業者名", "事業者法人個人区分", "事業者青白区分",
             "事業者郵便番号1", "事業者郵便番号2", "事業者所在地", "事業者電話番号1", "事業者電話番号2",
             "事業者電話番号3", "事業者メールアドレス", "業務区分(税務代理)", "事業者生年月日", "事業者職業",
             "事業者個人所轄税務署", "個人利用者識別番号"]


def write_db(path, people):
    """架空の事業者情報(達人から書き出した形。cp932・CRLF)。"""
    lines = [",".join(DB_HEADER)]
    for code, name, kana, birth, ao in people:
        r = dict.fromkeys(DB_HEADER, "")
        r.update({"事業者コード": code, "事業者名": name, "事業者名フリガナ": kana, "事業者生年月日": birth,
                  "事業者青白区分": ao, "事業者法人個人区分": "個人", "業務区分(税務代理)": "1"})
        lines.append(",".join(r.values()))
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(("\r\n".join(lines) + "\r\n").encode("cp932"))


def read_list(cfg):
    with open(cfg.out_dir / "依頼書一覧.csv", encoding="utf-8-sig") as f:
        return {r["フォルダ"]: r for r in csv.DictReader(f)}


def test_batch_codes_and_carry(cfg):
    s = run_batch(cfg)
    lst = read_list(cfg)
    assert lst["架空 太郎1"]["コードの決め方"] == "氏名一致" and lst["架空 太郎1"]["繰越有無"] == "あり"
    assert lst["架空 太郎3"]["事業者コード"] == "5000000003"          # 空白の違いは無視
    assert lst["架空 太郎2"]["コードの決め方"] == "対応表" and lst["架空 太郎2"]["繰越有無"] == "なし"
    assert "青白が達人(白色)" in lst["架空 太郎3"]["お知らせ"]
    # 達人にいない人は、既存の最大コードの次から仮コード
    assert lst["架空 太郎4"]["事業者コード"] == "5000000008" and lst["架空 太郎4"]["コードの決め方"] == "新規(仮コード)"
    assert lst["架空 太郎4"]["CSV出力"] == "あり"
    assert s["CSV出力"] == 4 and s["画面入力の対象"] == 4 and s["新規の人"] == 2
    only = (cfg.out_dir / "only_in_tatsujin.csv").read_text(encoding="utf-8-sig")
    assert "5000000007" in only and "5000000001" not in only


def test_batch_new_people_file(cfg):
    run_batch(cfg)
    raw = (cfg.out_dir / "事業者情報_新規追加.csv").read_bytes()
    assert b"\r\n" in raw
    rows = list(csv.DictReader(io.StringIO(raw.decode("cp932"))))
    assert list(rows[0].keys()) == DB_HEADER                 # 達人の事業者情報と同じ列
    r = {x["事業者コード"]: x for x in rows}
    assert set(r) == {"5000000002", "5000000008"}            # 対応表のコードでも達人にいなければ新規
    assert r["5000000008"]["事業者名"] == "架空\u3000太郎4"
    assert r["5000000008"]["事業者名フリガナ"] == "カクウ\u3000タロウ"
    assert r["5000000008"]["事業者生年月日"] == "19800505"
    assert r["5000000008"]["事業者法人個人区分"] == "個人" and r["5000000008"]["業務区分(税務代理)"] == "1"
    assert r["5000000002"]["事業者青白区分"] == "白色"


def test_batch_same_name_by_birthday(cfg):
    write_db(cfg.root / "data" / "事業者情報.csv", [
        ("5000000010", "架空　太郎1", "カクウ　タロウ", "19500101", "青色"),
        ("5000000011", "架空　太郎1", "カクウ　タロウ", "19800505", "青色")])
    run_batch(cfg)
    lst = read_list(cfg)
    assert lst["架空 太郎1"]["事業者コード"] == "5000000011"
    assert lst["架空 太郎1"]["コードの決め方"] == "同姓同名を生年月日で特定"


def test_batch_same_name_unresolved(cfg):
    write_db(cfg.root / "data" / "事業者情報.csv", [
        ("5000000010", "架空　太郎1", "カクウ　タロウ", "", "青色"),
        ("5000000011", "架空　太郎1", "カクウ　タロウ", "", "青色")])
    run_batch(cfg)
    r = read_list(cfg)["架空 太郎1"]
    assert r["CSV出力"] == "なし" and "同じ氏名が2人" in r["警告"]


def test_batch_kana_birthday_fallback(cfg):
    """旧字体などで氏名の字が違っても、フリガナと生年月日が一致すればその人。"""
    write_db(cfg.root / "data" / "事業者情報.csv", [("5000000020", "架空　太朗4", "ｶｸｳ ﾀﾛｳ", "19800505", "青色")])
    run_batch(cfg)
    r = read_list(cfg)["架空 太郎4"]
    assert r["事業者コード"] == "5000000020" and "字が達人と違う" in r["お知らせ"]


def test_batch_code_map_wrong_person_warns(cfg):
    """対応表のコードが達人では別の名前の人 → 他人のデータに上書きしないよう止める。"""
    (cfg.root / "data" / "顧客コード対応.csv").write_text("フォルダ名,事業者コード\n架空 太郎2,5000000007\n",
                                                       encoding="utf-8")
    run_batch(cfg)
    r = read_list(cfg)["架空 太郎2"]
    assert r["CSV出力"] == "なし" and "別の名前の人" in r["警告"]


def test_batch_same_name_different_birthday_warns(cfg):
    write_db(cfg.root / "data" / "事業者情報.csv", [("5000000001", "架空　太郎1", "カクウ　タロウ", "19600101", "青色")])
    run_batch(cfg)
    assert "生年月日が違う" in read_list(cfg)["架空 太郎1"]["警告"]


def test_batch_two_files_in_folder(cfg):
    src = next((cfg.root / "data" / "依頼書" / "架空 太郎1").glob("*.xlsx"))
    shutil.copy(src, src.with_name("古い版.xlsx"))
    run_batch(cfg)
    assert "2個ある" in read_list(cfg)["架空 太郎1"]["警告"]


def test_batch_ignores_non_irai_excel(cfg):
    from openpyxl import Workbook
    Workbook().save(cfg.root / "data" / "依頼書" / "架空 太郎1" / "メモ.xlsx")
    assert len(find_irai_files(cfg.root / "data" / "依頼書")["架空 太郎1"]) == 1


def test_tatsujin_csv_format(cfg):
    run_batch(cfg)
    d = next((cfg.out_dir / "import").glob("5000000001_*"))
    raw = (d / "5000000001_決算書_不動産所得用不動産所得の収入.CSV").read_bytes()
    assert b"\r\n" in raw
    rows = list(csv.reader(io.StringIO(raw.decode("cp932"))))
    assert rows[0][:2] == ["事業者コード", "5000000001"]
    assert rows[2][:2] == ["データ名称", "決算書_不動産所得用不動産所得の収入"]
    assert rows[3][0] == "行の属性" and len(rows[3]) == 19
    assert rows[4][0] == "通常明細行" and rows[4][7] == "該当"
    # 基本情報で空の項目(架空の依頼書は職業・還付口座などが空)がある人は、基本情報CSVを作らない(取り込むとエラーになる)
    assert not (d / "5000000001_基本情報.CSV").exists()
    assert "基本情報のインポートはしない" in read_list(cfg)["架空 太郎1"]["お知らせ"]
    # 白色の人は収支内訳書用のファイル名になる
    d2 = next((cfg.out_dir / "import").glob("5000000002_*"))
    assert (d2 / "5000000002_収支内訳書_不動産所得用不動産所得の収入.CSV").exists()


def test_batch_warning_person_gets_no_csv(cfg):
    p = next((cfg.root / "data" / "依頼書" / "架空 太郎1").glob("*.xlsx"))
    edit(p, "収支内訳書作成依頼", H199=5000)
    run_batch(cfg)
    assert read_list(cfg)["架空 太郎1"]["CSV出力"] == "なし"
    assert not list((cfg.out_dir / "import").glob("5000000001_*"))


# ------------------------------------------------------------ 画面入力(練習運転)

def test_input_blue_and_white(cfg):
    run_batch(cfg)
    d1, d2 = DryRunDriver(), DryRunDriver()
    run(cfg, d1, RunOptions(only={"5000000001"}))   # 青色・繰越あり
    run(cfg, d2, RunOptions(only={"5000000002"}))   # 白色・新規
    assert "KEYS o" in d1.log and "TYPE 雑費" in d1.log
    assert "KEYS n" in d2.log and "TYPE 雑費" not in d2.log   # 白色はホ雑費の科目名を打たない
    assert "TYPE 60000" in d1.log                               # 租税公課


def test_input_resume(cfg):
    run_batch(cfg)
    r1 = run(cfg, DryRunDriver(), RunOptions(limit=2))
    assert len(r1.unverified) == 2
    r2 = run(cfg, DryRunDriver(), RunOptions())
    assert r2.skipped_done == 2 and len(r2.unverified) == 2


def test_input_blank_clears_previous(cfg):
    """繰越の人で修繕費が空欄 → 修繕費の欄は Insert で消す(去年の金額を残さない)。"""
    p = next((cfg.root / "data" / "依頼書" / "架空 太郎1").glob("*.xlsx"))
    edit(p, "収支内訳書作成依頼", E90=None, C90=None)
    run_batch(cfg)
    d = DryRunDriver()
    run(cfg, d, RunOptions(only={"5000000001"}))
    assert "TYPE 33000" not in d.log
    # 内訳の表を先に入れて、帳票切替で1ページ目に戻ってから1ページ目を入れる
    last_switch = len(d.log) - 1 - d.log[::-1].index("WAIT_TITLE 帳票切替")
    page1 = d.log[last_switch:]
    # 1ページ目の15欄すべてで Insert を押す(金額のない欄・科目名も消す)
    assert page1.count("KEYS {INSERT}") == 15


def test_input_total_mismatch_stops(cfg):
    run_batch(cfg)
    for k in ("blue", "shushi"):
        cfg.kessan[k]["total"]["control"] = {"auto_id": "dummy"}
    res = run(cfg, DryRunDriver(total_reader=lambda pid: 1), RunOptions())
    assert res.aborted and len(res.failed) == 1
    res2 = run(cfg, DryRunDriver(total_reader=lambda pid: 1), RunOptions())
    assert "--retry" in res2.aborted


def test_stop_file(cfg, tmp_path):
    run_batch(cfg)
    stop = tmp_path / "STOP"
    stop.write_text("")
    res = run(cfg, DryRunDriver(stop), RunOptions())
    assert res.aborted and "STOP" in res.aborted


def test_resolve_keep(cfg):
    assert resolve(cfg, {"A": None}, "A", "yen", carryover=True) == KEEP


# ------------------------------------------------------------ 内訳の表(2ページ目)

def test_tables_grouped_by_bank(one):
    p, _ = one
    edit(p, "収支内訳書作成依頼", C75="架空マンション1100", D75="架空銀行", F75=1_000_000, G75=10_000)
    t = read_irai(p).kessan_tables()
    assert len(t["借入金利子の内訳"]) == 1                       # 同じ銀行はまとめる
    assert t["借入金利子の内訳"][0]["利子"] == 410_000
    assert t["修繕費の内訳"][0]["金額"] == 33_000


def test_guarantee_fee_blue(one):
    """青色: 保証料は支払手数料、保険料はその他の経費。"""
    p, exp = one
    edit(p, "収支内訳書作成依頼", H73=5_000, I73=2_000)
    it = read_irai(p)
    k = it.kessan_values()
    assert it.warnings == [] and k["支払手数料"] == 5_000 and k["その他の経費"] == 2_000
    assert k["交通費・雑費"] == exp["misc"] - 1_200   # 交通費は旅費交通費へ
    assert any("支払手数料に入れました" in x for x in it.infos)
    assert any("その他の経費に入れました" in x for x in it.infos)


def test_guarantee_fee_white_goes_to_misc(tmp_path):
    p = tmp_path / "白色.xlsx"
    exp = make_one(p, blue=False, n_bukken=1)
    edit(p, "収支内訳書作成依頼", H73=5_000, I73=2_000, J73=999)
    it = read_irai(p)
    assert it.kessan_values()["交通費・雑費"] == exp["misc"] + 7_000   # 保証料+保険料。その他は入れない
    assert any("その他" in x for x in it.infos)


def test_input_white_tables(cfg):
    p = next((cfg.root / "data" / "依頼書" / "架空 太郎2").glob("*.xlsx"))
    edit(p, "収支内訳書作成依頼", D90="2025/3/15")   # 日付が文字で書かれていても読む
    run_batch(cfg)
    d = DryRunDriver()
    run(cfg, d, RunOptions(only={"5000000002"}))   # 白色・新規
    assert "TYPE 架空銀行" in d.log and "TYPE 架空工務店" in d.log
    # どの欄も入力の前に Insert で消す。支払先は下段も Insert で消す。
    # 借入金 2行 × (4欄 + 下段1) = 10、修繕費 3行 × (5欄 + 下段2) = 21
    last_switch = len(d.log) - 1 - d.log[::-1].index("WAIT_TITLE 帳票切替")
    tables = d.log[d.log.index("KEYS {F5}"):last_switch]
    assert tables.count("KEYS {INSERT}") == 10 + 21
    assert "KEYS {DEL}" not in d.log
    i = d.log.index("WAIT_TITLE 年月日")     # 修繕費の支払日は「年月日」の画面で入れる(令和7年3月15日)
    assert [x for x in d.log[i:i + 12] if x.startswith("TYPE")] == ["TYPE 7", "TYPE 3", "TYPE 15"]


def test_input_too_many_banks_stops(cfg):
    p = next((cfg.root / "data" / "依頼書" / "架空 太郎2").glob("*.xlsx"))
    for i, bank in enumerate(["A銀行", "B銀行", "C銀行"]):
        edit(p, "収支内訳書作成依頼", **{f"C{75 + i}": "架空マンション1100", f"D{75 + i}": bank, f"G{75 + i}": 1000})
    run_batch(cfg)
    d = DryRunDriver()
    res = run(cfg, d, RunOptions(only={"5000000002"}))
    assert res.failed and "画面は2行まで" in res.failed[0][1]
    assert d.log == []                                 # 画面には触っていない


# ------------------------------------------------------------ 減価償却(新規物件)

def test_used_life_and_rate():
    import datetime as dt
    from jrd.genka import rate, used_life
    assert rate(47) == "0.022" and rate(15) == "0.067" and rate(3) == "0.334"
    assert used_life(47, None, dt.date(2025, 4, 1))[0] == 47
    assert used_life(47, dt.date(2025, 1, 1), dt.date(2025, 4, 1))[0] == 47          # 1年未満は新築扱い
    assert used_life(47, dt.date(2005, 4, 1), dt.date(2025, 4, 1))[0] == 31          # (564-240+48)/12=31
    assert used_life(15, dt.date(2005, 4, 1), dt.date(2025, 4, 1))[0] == 3           # 法定を超えたら×0.2
    assert used_life(47, dt.date(1970, 1, 1), dt.date(2025, 4, 1))[0] == 9


def _new_bukken(p, **cells):
    import datetime as dt
    base = {"H15": dt.datetime(2025, 3, 1), "L15": None, "R15": 30_000_000, "I15": 40, "K15": dt.datetime(2005, 3, 1)}
    base.update(cells)
    edit(p, "収支内訳書作成依頼", **base)


def test_genka_default_6_4(one):
    from jrd.genka import plan_assets
    p, _ = one
    _new_bukken(p)
    assets, report = plan_assets(read_irai(p), {"target_year": 2025})
    assert [a["取得価額"] for a in assets] == [7_200_000, 4_800_000]   # 3000万×40%=1200万 → 6:4
    assert [a["耐用年数"] for a in assets] == [31, 3]
    assert [a["償却月数"] for a in assets] == [10, 10]                  # 3月取得 → 10か月
    assert all(r[-1] == "" for r in report)


def test_genka_ratio_from_irai(one):
    from jrd.genka import plan_assets
    p, _ = one
    _new_bukken(p, P15=70, Q15=30)                                       # 躯体70% 設備30%
    assets, _ = plan_assets(read_irai(p), {"target_year": 2025})
    assert [a["取得価額"] for a in assets] == [8_400_000, 3_600_000]


def test_genka_bad_ratio_is_warned(one):
    from jrd.genka import plan_assets
    p, _ = one
    _new_bukken(p, P15=70, Q15=40)
    assets, report = plan_assets(read_irai(p), {"target_year": 2025})
    assert assets == [] and "100%にならない" in report[0][-1]


def test_genka_depreciation_matches_real_sample():
    """不動産の人の見本(9月取得・4か月): 建物 9,162,471×0.022 → 67,191、設備 6,108,314×0.072 → 146,599。"""
    from jrd.genka import rate
    assert int(9_162_471 * float(rate(46)) * 4 / 12) == 67_191
    assert int(6_108_314 * float(rate(14)) * 4 / 12) == 146_599


def test_genka_list_in_batch(cfg):
    p = next((cfg.root / "data" / "依頼書" / "架空 太郎1").glob("*.xlsx"))
    _new_bukken(p, W15=300_000)
    cfg.settings["genka"]["target_year"] = 2025       # 架空の依頼書の物件は2025年取得
    s = run_batch(cfg)
    with open(cfg.out_dir / "減価償却_新規物件一覧.csv", encoding="utf-8-sig") as f:
        allrows = list(csv.DictReader(f))
    rows = [r for r in allrows if r["フォルダ"] == "架空 太郎1"]   # 繰り越しの人: 今年取得の物件だけ
    assert [r["種類"] for r in rows] == ["建物", "建物附属設備", "一括償却資産"]
    # 新規の人は、取得が昔の物件も【要確認】で出す(画面には入れない)
    old = [r for r in allrows if r["フォルダ"] != "架空 太郎1"]
    assert old and all("【要確認】" in r["警告"] for r in old)
    assert rows[1]["取得価額"] == "4500000" and rows[2]["本年分の償却費"] == "100000"
    assert not (cfg.out_dir / "減価償却").exists()     # 減価償却の達人用のCSVは作らない


def test_purchase_costs_added_to_expenses(one):
    """物件情報の4列(購入時の諸費用)は、決算書の経費に足す。少額資産は消耗品費。"""
    p, exp = one
    edit(p, "収支内訳書作成依頼", S15=10_000, T15=2_000, U15=3_000, V15=4_000, X15=50_000)
    k = read_irai(p).kessan_values()
    assert k["租税公課"] == exp["tax"] + 10_000 and k["損害保険料"] == exp["ins"] + 2_000
    assert k["管理費"] == exp["kanri"] + 3_000 and k["交通費・雑費"] == exp["misc"] - 1_200 + 4_000
    assert k["消耗品費"] == 50_000


def test_genka_subtracts_ikkatsu_and_shogaku(one):
    from jrd.genka import plan_assets
    p, _ = one
    _new_bukken(p, W15=300_000, X15=100_000)
    assets, report = plan_assets(read_irai(p), {"target_year": 2025})
    assert [a["取得価額"] for a in assets] == [7_200_000, 4_400_000, 300_000]   # 設備480万−30万−10万、一括償却30万
    assert "一括償却300,000" in report[0][13] and report[2][6] == 300_000


def test_genka_matches_real_sample_split():
    """不動産の人の見本: 建物 9,162,471 / 設備 6,108,314 は 6:4 の分け方と一致する。"""
    building = 9_162_471 + 6_108_314
    assert round(building * 0.6) == 9_162_471


def test_white_shogaku_goes_to_misc(tmp_path):
    p = tmp_path / "白色.xlsx"
    exp = make_one(p, blue=False, n_bukken=1)
    edit(p, "収支内訳書作成依頼", X15=50_000)
    k = read_irai(p).kessan_values()
    assert k["交通費・雑費"] == exp["misc"] + 50_000 and k["消耗品費"] == 0


def test_input_launches_app_first(cfg):
    """達人を開くところから始める(開くのは最初の1回だけ)。"""
    run_batch(cfg)
    d = DryRunDriver()
    run(cfg, d, RunOptions())
    assert d.log[0] == "LAUNCH 所得税の達人" and d.log.count("LAUNCH 所得税の達人") == 1


def test_input_launch_failure_stops(cfg):
    from jrd.drivers import Abort
    run_batch(cfg)

    class NoApp(DryRunDriver):
        def ensure_app(self, launch):
            raise Abort("起動ファイルが見つかりません")
    d = NoApp()
    res = run(cfg, d, RunOptions())
    assert "達人を開けませんでした" in res.aborted and not any(x.startswith("TYPE") for x in d.log)


def test_input_open_existing_waits_for_screens(cfg):
    """繰越の人: 開く → 業務メニュー → 決算書・内訳書の一覧 の順に、画面の名前を確かめながら進む。"""
    run_batch(cfg)
    d = DryRunDriver()
    run(cfg, d, RunOptions(only={"5000000001"}))
    i = [d.log.index(f"WAIT_TITLE {t}") for t in ("開く", "業務メニュー", "決算書・内訳書の一覧")]
    assert i == sorted(i)
    assert "IF_TITLE 所得税の達人(令和07年分版)" in d.log


def test_input_stops_if_old_year_opened(cfg):
    """「データを開きます。よろしいですか？」が出たら(去年のデータの可能性)、キャンセルして止める。"""
    run_batch(cfg)

    class OldData(DryRunDriver):
        def title_is(self, title):
            self.log.append(f"IF_TITLE {title}")
            return True
    d = OldData()
    res = run(cfg, d, RunOptions(only={"5000000001"}))
    assert res.aborted and "翌期繰越" in res.aborted
    assert d.log[d.log.index("IF_TITLE 所得税の達人(令和07年分版)") + 1] == "KEYS {ESC}"
    assert not any(x.startswith("TYPE") and x != "TYPE 5000000001" for x in d.log)   # 金額は打っていない


def test_reads_next_years_form(tmp_path):
    """令和8年分の依頼書(見出しの「2025」が「2026」になったもの)も同じように読める。"""
    from openpyxl import load_workbook
    p = tmp_path / "2026.xlsx"
    make_one(p, blue=True, n_bukken=2)
    before = read_irai(p)
    wb = load_workbook(p)
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and not c.value.startswith("=") and "2025" in c.value:
                    c.value = c.value.replace("2025", "2026")
    wb.save(p)
    after = read_irai(p)
    assert after.warnings == [] and after.kessan_values() == before.kessan_values()
    assert after.kessan_tables() == before.kessan_tables() and after.basic["生年月日（和暦）"]


def test_batch_carry_list(cfg):
    run_batch(cfg)
    with open(cfg.out_dir / "翌期繰越リスト.csv", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    assert [r["個人コード"] for r in rows] == ["5000000001", "5000000003"]   # 達人にいる人だけ(新規は除く)


def test_batch_uses_only_code_prefix_5(cfg):
    """「5」で始まる番号の人だけを使う。ほかの番号の人は照合にも番号付けにも使わない。"""
    write_db(cfg.root / "data" / "事業者情報.csv", [
        ("1100000004", "架空　太郎1", "カクウ　タロウ", "19800505", "青色"),   # 同じ名前でも5番台でない
        ("5000000001", "架空　太郎3", "カクウ　タロウ", "19900101", "青色"),
        ("9000000000", "別人　次郎", "ベツジン　ジロウ", "19700101", "白色")])
    run_batch(cfg)
    lst = read_list(cfg)
    assert lst["架空 太郎1"]["コードの決め方"] == "新規(仮コード)"
    assert lst["架空 太郎1"]["事業者コード"] == "5000000002"            # 9000000000 の続きにはしない


def test_input_skip_save_only_one_person(cfg):
    run_batch(cfg)
    res = run(cfg, DryRunDriver(), RunOptions(skip_save=True, progress_file="p.jsonl"))
    assert len(res.unverified) == 1


def _to_year(p, year):
    from openpyxl import load_workbook
    wb = load_workbook(p)
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and not c.value.startswith("=") and "2025" in c.value:
                    c.value = c.value.replace("2025", str(year))
    wb.save(p)


def test_batch_picks_this_years_form(cfg):
    """同じフォルダに去年と今年の依頼書があれば、今年(irai.year)の分だけ使う。"""
    d = cfg.root / "data" / "依頼書" / "架空 太郎1"
    src = next(d.glob("*.xlsx"))
    new = d / "2026年分" / "依頼書.xlsx"
    new.parent.mkdir()
    shutil.copy(src, new)
    _to_year(new, 2026)
    run_batch(cfg, year=2026)
    r = read_list(cfg)["架空 太郎1"]
    assert r["ファイル"] == "依頼書.xlsx" and r["CSV出力"] == "あり" and "ほかの年の依頼書は使わない" in r["お知らせ"]


def test_batch_old_year_only_stops(cfg):
    """去年の依頼書しかない人は止める(去年の数字を今年に入れないため)。--year 2025 なら読む(試し運転用)。"""
    run_batch(cfg, year=2026)
    r = read_list(cfg)["架空 太郎1"]
    assert "2025年分(対象は2026年分)" in r["警告"] and r["CSV出力"] == "なし"
    run_batch(cfg, year=2025)
    assert read_list(cfg)["架空 太郎1"]["CSV出力"] == "あり"


def test_batch_only_folder(cfg):
    s = run_batch(cfg, only_folders=["架空 太郎3"])
    assert s["フォルダ数"] == 1 and list(read_list(cfg)) == ["架空 太郎3"]


def test_batch_folder_name_mismatch_noted(cfg):
    """ファイル名は使わない。フォルダ名と依頼書の中の氏名が違えば、お知らせに出す。"""
    d = cfg.root / "data" / "依頼書"
    (d / "架空 太郎2").rename(d / "見本 花子")
    run_batch(cfg)
    lst = read_list(cfg)
    assert "フォルダ名と依頼書の氏名" in lst["見本 花子"]["お知らせ"]
    assert "フォルダ名と依頼書の氏名" not in lst["架空 太郎1"]["お知らせ"]


def test_batch_kind_folders_and_exclude(cfg):
    """2026フォルダ → 依頼の種類フォルダ → 個人名フォルダ。【提出用】は見ない。"""
    d = cfg.root / "data" / "依頼書"
    full, only = d / "確定申告まで", d / "収支内訳書のみ"
    full.mkdir(); only.mkdir()
    (d / "架空 太郎1").rename(full / "架空 太郎1")
    (d / "架空 太郎2").rename(only / "架空 太郎2")
    (d / "架空 太郎3").rename(only / "【提出用】架空 太郎3")
    shutil.rmtree(d / "架空 太郎4")
    cfg.settings["irai"]["person_depth"] = 2
    s = run_batch(cfg)
    lst = read_list(cfg)
    assert set(lst) == {"架空 太郎1", "架空 太郎2"} and s["フォルダ数"] == 2
    assert lst["架空 太郎1"]["依頼の種類"] == "申告まで全部" and lst["架空 太郎2"]["依頼の種類"] == "決算書だけ"
    run_batch(cfg, only_folders=["架空 太郎2"])
    assert list(read_list(cfg)) == ["架空 太郎2"]


def _clear_basic_blank(cfg):
    path = cfg.out_dir / "plan.csv"
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    for r in rows:
        r["基本情報の空欄"] = r["印刷しない理由"] = ""
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, list(rows[0].keys()), lineterminator="\r\n")
        w.writeheader()
        w.writerows(rows)


def test_input_basic_blank_no_print(cfg):
    """基本情報が足りない人: 基本情報のインポートはしない。入力・保存はする。印刷はせずフォルダだけ作り、要確認の一覧に書く。
    データはステータスを付けずに閉じる。"""
    d = cfg.root / "data" / "依頼書"
    (d / "確定申告").mkdir()
    (d / "架空 太郎1").rename(d / "確定申告" / "架空 太郎1")
    cfg.settings["irai"]["person_depth"] = 2
    run_batch(cfg)
    dr = DryRunDriver()
    run(cfg, dr, RunOptions(only={"5000000001"}))
    assert "WAIT_TITLE インポートファイルの選択" not in dr.log      # 基本情報のインポートはしない
    assert "WAIT_TITLE インポート対象フォルダの指定" in dr.log      # 帳票データのインポートはする
    assert "KEYS ^s" in dr.log and not any(x.startswith("SAVE_PDF") for x in dr.log)
    assert "KEYS {END}" not in dr.log[dr.log.index("KEYS c"):]     # ステータスは選ばない
    with open(cfg.out_dir / "要確認_印刷していない人.csv", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    assert rows[0]["顧客コード"] == "5000000001" and "電話番号_住所" in rows[0]["理由"]
    assert Path(rows[0]["印刷用フォルダ"]).is_dir()


def test_input_prints_pdf_by_kind(cfg):
    """保存のあとPDFを作る。決算書だけの人は提出用(OCR)、申告まで全部の人は控用。保存しない運転では作らない。"""
    d = cfg.root / "data" / "依頼書"
    (d / "収支内訳書").mkdir(); (d / "確定申告").mkdir()
    (d / "架空 太郎2").rename(d / "収支内訳書" / "架空 太郎2")   # 白色
    (d / "架空 太郎1").rename(d / "確定申告" / "架空 太郎1")     # 青色
    cfg.settings["irai"]["person_depth"] = 2
    run_batch(cfg)
    _clear_basic_blank(cfg)            # 架空の依頼書は電話が空なので、印刷する人として試す
    dr = DryRunDriver()
    run(cfg, dr, RunOptions(only={"5000000002"}))
    pdf = [x.split("/")[-2:] for x in dr.log if x.startswith("SAVE_PDF")]
    assert pdf == [["架空 太郎2", "収支内訳書.pdf"], ["架空 太郎2", "控用_一時.pdf"]]
    assert any("収支内訳書【提出用】/架空 太郎2/収支内訳書.pdf" in x for x in dr.log)
    assert "REST_PDF 控用_一時.pdf -2 -> 別紙.pdf" in dr.log
    assert dr.log.index("WAIT_TITLE 帳票の一括印刷") > dr.log.index("KEYS ^s")   # 保存(Ctrl+S)のあと
    # 決算書の画面は F2 で閉じる(ESC は印刷のあと業務メニューを閉じるときだけ)
    assert "KEYS {F2}" in dr.log and "KEYS {ESC}" not in dr.log[:dr.log.index("WAIT_STABLE 業務メニュー")]
    i_esc = dr.log.index("KEYS {ESC}")
    assert dr.log[i_esc:].index("KEYS %f") > 0
    dr1 = DryRunDriver()
    run(cfg, dr1, RunOptions(only={"5000000001"}))
    # 印刷画面は申告書タブから開くので、申告書 → 決算書 の順
    assert [x.split("/")[-1] for x in dr1.log if x.startswith("SAVE_PDF")] == ["申告書.pdf", "決算書.pdf"]
    assert any("確定申告【提出用】/架空 太郎1/申告書.pdf" in x for x in dr1.log)
    # 印刷のあと、ファイル → データを閉じる → ステータスは 作成完了(印刷済)= 一番下 / 作成完了 = 一番下から上2回 → はい
    tail = dr1.log[dr1.log.index("KEYS c"):]
    seg = tail[tail.index("KEYS {END}"):tail.index("IF_TITLE 所得税の達人(令和07年分版)")]
    assert "KEYS {UP}" not in seg and "KEYS {DOWN}" not in seg and "KEYS {ENTER}" in seg
    assert tail[tail.index("KEYS {END}") - 2] == "KEYS {DOWN}"          # 下1回で一覧を開いてから
    tail2 = dr.log[dr.log.index("KEYS c"):]
    assert tail2[tail2.index("KEYS {END}"):tail2.index("KEYS {ENTER}")].count("KEYS {UP}") == 2
    dr2 = DryRunDriver()
    run(cfg, dr2, RunOptions(only={"5000000002"}, skip_save=True, retry={"5000000002"}, progress_file="p2.jsonl"))
    assert not any(x.startswith("SAVE_PDF") for x in dr2.log)


def test_pdf_split_and_rest(tmp_path):
    """合算PDFを1ページずつに分ける。控用PDFの先頭を除いた残りがあれば別紙として残す。"""
    from pypdf import PdfReader, PdfWriter
    from jrd.pdftools import rest_pages, split_pages

    def make(path, n):
        w = PdfWriter()
        for _ in range(n):
            w.add_blank_page(width=595, height=842)
        with open(path, "wb") as f:
            w.write(f)
    src = tmp_path / "合算.pdf"
    make(src, 4)
    names = [tmp_path / f"{i}.pdf" for i in range(1, 5)]
    split_pages(src, names)
    assert all(len(PdfReader(str(n)).pages) == 1 for n in names)
    make(src, 2)                                   # 切り離さずに印刷した(A3で2ページ)→ 止める
    with pytest.raises(ValueError, match="切り離して"):
        split_pages(src, names)
    kou = tmp_path / "控用.pdf"
    make(kou, 6)
    assert rest_pages(kou, 4, tmp_path / "別紙.pdf") and len(PdfReader(str(tmp_path / "別紙.pdf")).pages) == 2
    make(kou, 4)
    assert not rest_pages(kou, 4, tmp_path / "別紙2.pdf") and not (tmp_path / "別紙2.pdf").exists()


def test_formula_sheet_names_without_quotes(tmp_path):
    """確認用の計算式でシート名に ' が付いていない依頼書(収支内訳書作成依頼!J15)も同じように読める。"""
    from openpyxl import load_workbook
    p = tmp_path / "引用符なし.xlsx"
    make_one(p, blue=True, n_bukken=3)
    before = read_irai(p)
    wb = load_workbook(p)
    for row in wb["確認用"].iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                c.value = re.sub(r"'([^']+)'!", r"\1!", c.value)
    wb.save(p)
    after = read_irai(p)
    assert after.warnings == [] and after.kessan_values() == before.kessan_values()
    assert after.kessan_tables() == before.kessan_tables() and len(after.bukken) == 3


def test_loan_name_without_room_number(one):
    """借入金の物件名に部屋番号が付いていなくても、物件名だけで物件情報と結び付ける。"""
    p, exp = one
    it0 = read_irai(p)
    room = _s_room = it0.bukken[0].get("部屋番号")
    assert room                                         # 架空の依頼書は部屋番号あり
    name = it0.bukken[0]["物件名"]
    edit(p, "収支内訳書作成依頼", C73=f"{name}")        # 部屋番号なしで書く
    it = read_irai(p)
    assert not any("物件情報にない" in w for w in it.warnings)
    assert it.kessan_values()["土地等を取得するための負債の利子"] == it0.kessan_values()["土地等を取得するための負債の利子"]


def test_strip_citrix_suffix():
    from jrd.drivers import strip_remote
    assert strip_remote("開く - \\\\リモート") == "開く"
    assert strip_remote("開く - \\リモート") == "開く"
    assert strip_remote("所得税の達人(令和07年分版) for Cube - \\\\Remote") == "所得税の達人(令和07年分版) for Cube"
    assert strip_remote("帳票の一括印刷") == "帳票の一括印刷"


def test_land_ratio_written_as_percent(one):
    """利息の土地割合が「30%」のような文字でも読む。空欄ならお知らせを出す。"""
    p, exp = one
    edit(p, "収支内訳書作成依頼", Y15="３０％")
    k = read_irai(p).kessan_values()
    assert k["土地等を取得するための負債の利子"] == round(exp["interest"] * 0.3)
    # 利息の土地割合が空欄なら、1 - 建物比率(建物比率40% → 土地60%)
    edit(p, "収支内訳書作成依頼", Y15=None, Y16=None, I15=0.4, I16="40%")
    it = read_irai(p)
    assert it.kessan_values()["土地等を取得するための負債の利子"] == round(exp["interest"] * 0.6)
    assert any("建物比率から" in x for x in it.infos)
    # どちらも空欄なら土地50%で計算して要確認
    edit(p, "収支内訳書作成依頼", I15=None, I16=None)
    it = read_irai(p)
    assert it.kessan_values()["土地等を取得するための負債の利子"] == round(exp["interest"] * 0.5)
    assert any("建物比率も空欄" in x for x in it.infos)


def test_land_interest_only_when_loss(cfg):
    """土地等の負債の利子は、所得金額(収入 − 経費 − 画面から読んだ減価償却費)がマイナスのときだけ入れる。"""
    run_batch(cfg)
    land = next(x for x in read_irai(next((cfg.root / "data" / "依頼書" / "架空 太郎1").glob("*.xlsx")))
                .kessan_values().items() if x[0] == "土地等を取得するための負債の利子")[1]
    assert land
    d = DryRunDriver(copied=["99,999,999"])        # 減価償却費が大きい → 赤字 → 入れる
    run(cfg, d, RunOptions(only={"5000000001"}))
    assert "COPY" in d.log and f"TYPE {land}" in d.log
    d = DryRunDriver(copied=["0"])                 # 減価償却費0 → 黒字 → 入れない(Insert で消す)
    run(cfg, d, RunOptions(only={"5000000001"}, retry={"5000000001"}))
    assert f"TYPE {land}" not in d.log
    assert not any(x.startswith("STOP") and "所得金額" in x for x in d.log)



def test_client_path_for_citrix():
    from pathlib import PureWindowsPath
    from jrd.gui_input import client_path
    p = PureWindowsPath(r"C:\Users\u\Documents\JRD\out\import\5000000001_テスト")
    assert client_path(p) == r"\\Client\C$\Users\u\Documents\JRD\out\import\5000000001_テスト"


def test_input_imports_before_kessan(cfg):
    """開いたら先に帳票データのインポート(取り込み用フォルダを \\\\Client\\C$ の名前で入れる)、そのあと決算書。"""
    run_batch(cfg)
    dr = DryRunDriver()
    run(cfg, dr, RunOptions(only={"5000000001"}))
    i_imp = dr.log.index("WAIT_TITLE インポート対象フォルダの指定")
    path = dr.log[i_imp + 4]
    assert path.startswith("TYPE ") and "import" in path and path.rstrip().endswith("架空 太郎1")
    assert i_imp < dr.log.index("WAIT_TITLE 決算書・内訳書の一覧")


def test_csv_fixes_for_import():
    import datetime as dt
    from jrd.irai import wareki
    from jrd.tatsujin import _split_width
    assert wareki(46096) == wareki(20260315) == wareki("2026/3/15") == wareki(dt.date(2026, 3, 15)) == "令和8年3月15日"
    up, low = _split_width("あ" * 20)
    assert up == "あ" * 14 and low == "あ" * 6
    assert _split_width("ABCクリニック") == ("ABCクリニック", "")


def test_basic_csv_fills_from_tatsujin_and_sex(one):
    """基本情報CSV: 性別は依頼書(空なら男)。依頼書が空欄の項目は達人の事業者情報の値を入れる。"""
    from jrd.tatsujin import basic_rows
    p, _ = one
    it = read_irai(p)
    it.basic["職業"] = ""
    d = dict(basic_rows(it, {"事業者職業": "会社員", "事業者生年月日": "19800505"}))
    assert d["性別"] == "男" and d["職業"] == "会社員"
    it.basic["性別"] = "女性"
    assert dict(basic_rows(it))["性別"] == "女"


def test_basic_rows_values(one):
    from jrd.tatsujin import basic_rows
    p, _ = one
    kv = dict(basic_rows(read_irai(p)))
    assert kv["青白区分"] == "青色" and kv["生年月日"] == "昭和55年5月5日" and kv["郵便番号"] == "000-0000"



def test_local_gov_donation():
    from jrd.tatsujin import is_local_gov
    for n in ["北海道上士幌町", "宮崎県都城市", "東京都", "大阪府", "東京都千代田区", "北海道", "○○村役場", "　佐賀県 唐津市 "]:
        assert is_local_gov(n), n
    for n in ["認定NPO法人○○", "日本赤十字社", "公益財団法人○○", "○○大学", "社会福祉法人○○会", "", "国境なき医師団"]:
        assert not is_local_gov(n), n


def test_cursor_row_empty_by_color():
    """表の今いる行(水色)に黒い字があるかで、空の行か見分ける。緑の縦線は字に数えない。上に重なった画面は見ない。"""
    from PIL import Image, ImageDraw
    from jrd.screen import cursor_row_empty
    im = Image.new("RGB", (600, 300), (255, 255, 255))
    d = ImageDraw.Draw(im)
    d.rectangle((20, 100, 580, 120), fill=(225, 255, 255))
    for x in (150, 300, 450):
        d.line((x, 100, x, 120), fill=(0, 94, 70))
    d.rectangle((250, 50, 400, 200), fill=(240, 240, 240))       # 上に重なった画面
    d.text((260, 105), "ABC", fill=(0, 0, 0))
    assert cursor_row_empty(im)[0] is True
    d.text((30, 104), "ABC", fill=(0, 0, 0))
    assert cursor_row_empty(im)[0] is False
    assert cursor_row_empty(Image.new("RGB", (100, 100), (255, 255, 255)))[0] is None


def test_input_assets_into_empty_rows(cfg):
    """新規物件の資産を、減価償却の表の空の行に入れる。使っている行は Enter で飛ばす(上書きしない)。
    一括償却資産は償却方法を一括償却にして、耐用年数は入れない。資産は1ページ目の入力より前。"""
    p = next((cfg.root / "data" / "依頼書" / "架空 太郎1").glob("*.xlsx"))
    _new_bukken(p, W15=300_000)
    cfg.settings["genka"]["target_year"] = 2025
    run_batch(cfg)
    dr = DryRunDriver()
    # 1行目・2行目は使っている → 3行目が空。入れたら字が見える(False) → 次の行は空 …
    dr.rows = [False, False, True, False, True, False, True, False]
    run(cfg, dr, RunOptions(only={"5000000001"}))
    log = dr.log
    assert log.count("WAIT_TITLE 減価償却資産の登録") == 3            # 建物・設備・一括償却資産
    first = log.index("WAIT_TITLE 減価償却資産の登録")
    assert log[:first].count("ROW_EMPTY False") == 2                 # 使っている2行は飛ばした
    pastes = [x for x in log if x.startswith("PASTE ")]
    # 名称・面積・単位・令和7年・3月・取得価額・耐用年数(築20年の中古: 躯体31年・設備3年)
    assert pastes[:7] == ["PASTE 架空マンション1", "PASTE 25.5", "PASTE ㎡", "PASTE 7", "PASTE 3", "PASTE 7200000",
                          "PASTE 31"]
    assert pastes[12:14] == ["PASTE 4500000", "PASTE 3"]
    third = [i for i, x in enumerate(log) if x == "WAIT_TITLE 減価償却資産の登録"][2]
    seg = log[third:log.index("KEYS ^{ENTER}", third)]
    assert "PASTE 一括償却資産" in seg and seg.count("KEYS {DOWN}") == 3   # 一覧を開いて 下2回で一括償却
    assert log.index("KEYS ^{ENTER}", third) < log.index("KEYS {ENTER}", log.index("KEYS {F5}", third))


def test_asset_name_fits_16():
    from jrd.genka import fit_name
    assert fit_name("スパシエルクス光が丘") == ("スパシエルクス光が丘", False)
    assert fit_name("スパシエルクス光が丘", "", "　設備") == ("スパシエルクス光が丘　設備", False)
    long = "グランドメゾン東京都千代田区一番町レジデンス"
    n, cut = fit_name(long, "101", "　設備")
    assert cut and n == "グランドメゾン101　設備"          # 地名っぽいところ(東京都〜)から後ろを切る
    assert fit_name(long)[0] == "グランドメゾン"
    # 地名がなくて長いときは後ろを切る
    n2, cut2 = fit_name("アイウエオカキクケコサシスセソタチツテト", "", "　設備")
    assert cut2 and n2.endswith("　設備") and len(n2) == 16
    assert fit_name("ABCDEFGHIJKLMNOPQR")[0] == "ABCDEFGHIJKLMNOP"   # 半角も1文字


def _blue_deduction_pressed(log) -> bool:
    """1ページ目(最後の帳票切替のあと)で、スペース → Enter(青色申告特別控除額)を押したか。"""
    i = max(j for j, x in enumerate(log) if x == "WAIT_TITLE 帳票切替")
    tail = log[i:]
    return any(tail[k] == "KEYS  " and tail[k + 2] == "KEYS {ENTER}" for k in range(len(tail) - 2))


def test_blue_deduction_only_when_profit(cfg):
    """⑲がプラスの人だけ青色申告特別控除額(スペース → Enter で10万円)。物件8件以上なら要確認(印刷しない)。"""
    run_batch(cfg)
    d = DryRunDriver(copied=["0"])                 # 減価償却費0 → 黒字 → 入れる
    run(cfg, d, RunOptions(only={"5000000001"}))
    assert _blue_deduction_pressed(d.log)
    d = DryRunDriver(copied=["99,999,999"])        # 赤字 → 入れない
    run(cfg, d, RunOptions(only={"5000000001"}, retry={"5000000001"}, progress_file="p2.jsonl"))
    assert not _blue_deduction_pressed(d.log)
    # 物件8件以上で黒字 → 10万円で入れて、要確認(印刷しない)
    path = cfg.out_dir / "plan.csv"
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    for r in rows:
        r["物件数"] = "8"
        r["印刷しない理由"] = r["基本情報の空欄"] = ""
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, list(rows[0].keys()), lineterminator="\r\n")
        w.writeheader()
        w.writerows(rows)
    d = DryRunDriver(copied=["0"])
    run(cfg, d, RunOptions(only={"5000000001"}, retry={"5000000001"}, progress_file="p3.jsonl"))
    assert _blue_deduction_pressed(d.log) and not any(x.startswith("SAVE_PDF") for x in d.log)
    with open(cfg.out_dir / "要確認_印刷していない人.csv", encoding="utf-8-sig") as f:
        assert "物件が8件" in list(csv.DictReader(f))[0]["理由"]


def test_zeirishi_change_all_5(cfg):
    """税理士の一括変更: 5の先頭から1人ずつ開いて変える。5で始まらない人・同じ人が開いたら終わる。"""
    from jrd.zeirishi import parse_title, run_zeirishi
    t = "所得税の達人(令和07年分版) for Cube － [5000000001 架空　太郎 令和 7年分 確定(一般) 白色] - \\\\リモート"
    assert parse_title(t) == ("5000000001", "令和7年分")
    dr = DryRunDriver()
    dr.app_titles = [t, t.replace("5000000001", "5000000003"), t.replace("5000000001", "5000000003")]
    res = run_zeirishi(cfg, dr)
    assert res["変更した人数"] == 2 and res["最後の人"] == "5000000003"
    assert dr.log.count("KEYS {F3}") == 2 and dr.log.count("KEYS ^{ENTER}") == 2
    assert dr.log.index("TYPE 5") < dr.log.index("KEYS {F3}")
    assert dr.log.index("KEYS c") < len(dr.log) - 1 and "KEYS %n" in dr.log   # 最後は保存しないで閉じる
    with open(cfg.out_dir / "税理士変更_記録.csv", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    assert [r["結果"] for r in rows] == ["変更", "変更", "終わり(変えていない)"]
    # 途中から: --skip 10 は 5 のあと下10回
    dr2 = DryRunDriver()
    dr2.app_titles = [t.replace("5000000001", "6000000001")]
    assert run_zeirishi(cfg, dr2, skip=10)["変更した人数"] == 0 and "KEYS {DOWN 10}" in dr2.log
    # --limit 1: 1人変えたら、保存して閉じる
    dr3 = DryRunDriver()
    dr3.app_titles = [t]
    assert run_zeirishi(cfg, dr3, limit=1)["変更した人数"] == 1
    assert dr3.log.index("KEYS c") < dr3.log.index("KEYS %y", dr3.log.index("KEYS c"))


def test_zeirishi_retry_when_list_fails(cfg):
    """F3 のあと税理士一覧が出ないときは Enter → Esc → 保存しないで閉じて、同じ人を開き直す。"""
    from jrd.zeirishi import run_zeirishi
    t = "所得税の達人(令和07年分版) for Cube － [5000000001 架空　太郎 令和 7年分 確定(一般) 白色]"
    dr = DryRunDriver()
    dr.app_titles = [t, t]                     # 1回目と、開き直したあと
    dr.fail_titles = ["税理士一覧"]
    assert run_zeirishi(cfg, dr, limit=1)["変更した人数"] == 1
    assert dr.log.count("KEYS {F3}") == 2 and dr.log.count("KEYS %n") == 1
    i = dr.log.index("KEYS %n")
    assert "KEYS {DOWN}" not in dr.log[i:i + 12]                # 同じ人なので下には動かない
    # 開き直したら別の人が開いた → 止める
    dr2 = DryRunDriver()
    dr2.app_titles = [t, t.replace("5000000001", "5000000002")]
    dr2.fail_titles = ["税理士一覧"]
    with pytest.raises(Abort):
        run_zeirishi(cfg, dr2, limit=1)


def test_zeirishi_basic_window_slow(cfg):
    """基本情報の登録が出ないとき、業務メニューが前にあればもう一度 Enter。"""
    from jrd.zeirishi import run_zeirishi
    t = "所得税の達人(令和07年分版) for Cube － [5000000001 架空　太郎 令和 7年分 確定(一般) 白色]"
    class Dr(DryRunDriver):
        def is_shown(self, title):          # 1回目だけ「業務メニューが前にある」(あとで閉じるときは消える)
            r = super().is_shown(title)
            if r:
                self.shown = set()
            return r
    dr = Dr()
    dr.app_titles = [t]
    dr.fail_titles = ["基本情報の登録"]
    dr.shown = {"業務メニュー"}
    assert run_zeirishi(cfg, dr, limit=1)["変更した人数"] == 1
    assert dr.log.count("WAIT_TITLE 基本情報の登録") == 2
    # 何も見えない → 止める
    dr2 = DryRunDriver()
    dr2.app_titles = [t]
    dr2.fail_titles = ["基本情報の登録"]
    with pytest.raises(Abort):
        run_zeirishi(cfg, dr2, limit=1)
