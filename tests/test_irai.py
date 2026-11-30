"""架空の依頼書で、読み取り → 取りこぼし確認 → 達人CSV → 画面入力(練習運転)を確かめる。"""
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
from jrd.drivers import DryRunDriver  # noqa: E402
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
    assert k["修繕費"] == exp["repair"] and k["交通費・雑費"] == exp["misc"]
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
    (tmp_path / "data" / "tatsujin_existing.csv").write_bytes(
        "事業者コード,事業者名\r\n5000000001,架空　太郎1\r\n5000000003,架空太郎3\r\n".encode("cp932"))
    (tmp_path / "data" / "顧客コード対応.csv").write_text("フォルダ名,事業者コード\n架空 太郎2,5000000002\n",
                                                        encoding="utf-8")
    return Config.load(tmp_path / "config", tmp_path)


def read_list(cfg):
    with open(cfg.out_dir / "依頼書一覧.csv", encoding="utf-8-sig") as f:
        return {r["フォルダ"]: r for r in csv.DictReader(f)}


def test_batch_codes_and_carry(cfg):
    s = run_batch(cfg)
    lst = read_list(cfg)
    assert lst["架空 太郎1"]["コードの決め方"] == "氏名一致" and lst["架空 太郎1"]["繰越有無"] == "あり"
    assert lst["架空 太郎3"]["事業者コード"] == "5000000003"          # 空白の違いは無視
    assert lst["架空 太郎2"]["コードの決め方"] == "対応表" and lst["架空 太郎2"]["繰越有無"] == "なし"
    assert lst["架空 太郎4"]["CSV出力"] == "なし" and "コードが決まらない" in lst["架空 太郎4"]["警告"]
    assert s["CSV出力"] == 3 and s["画面入力の対象"] == 3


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
    basic = list(csv.reader(io.StringIO((d / "5000000001_基本情報.CSV").read_bytes().decode("cp932"))))
    kv = {r[0]: r[1] for r in basic[4:]}
    assert kv["青白区分"] == "青色" and kv["生年月日"] == "昭和55年5月5日" and kv["郵便番号"] == "000-0000"
    assert "メールアドレス" not in kv          # 空欄の項目は書かない(前年の値を残す)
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
    assert "KEYS ^o" in d1.log and "TYPE 雑費" in d1.log
    assert "KEYS ^n" in d2.log and "TYPE 雑費" not in d2.log   # 白色はホ雑費の科目名を打たない
    assert "TYPE 60000" in d1.log                               # 租税公課


def test_input_resume(cfg):
    run_batch(cfg)
    r1 = run(cfg, DryRunDriver(), RunOptions(limit=2))
    assert len(r1.unverified) == 2
    r2 = run(cfg, DryRunDriver(), RunOptions())
    assert r2.skipped_done == 2 and len(r2.unverified) == 1


def test_input_blank_keeps_previous(cfg):
    """繰越の人で修繕費が空欄 → 修繕費の欄には何も打たない(前年の値を残す)。"""
    p = next((cfg.root / "data" / "依頼書" / "架空 太郎1").glob("*.xlsx"))
    edit(p, "収支内訳書作成依頼", E90=None, C90=None)
    run_batch(cfg)
    d = DryRunDriver()
    run(cfg, d, RunOptions(only={"5000000001"}))
    assert "TYPE 33000" not in d.log
    page1 = d.log[:d.log.index("KEYS {PGDN}")]
    assert page1.count("KEYS ^a") == 6       # 1ページ目の7欄のうち修繕費だけ飛ばす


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


def test_guarantee_fee_is_noted(one):
    p, _ = one
    edit(p, "収支内訳書作成依頼", H73=5_000)
    it = read_irai(p)
    assert it.warnings == [] and any("保証料" in x for x in it.infos)


def test_input_white_tables(cfg):
    run_batch(cfg)
    d = DryRunDriver()
    run(cfg, d, RunOptions(only={"5000000002"}))   # 白色・新規
    assert "TYPE 架空銀行" in d.log and "TYPE 架空工務店" in d.log
    # 借入金は1行だけ → 2行目(4欄)を消す。修繕費は1行だけ → 2・3行目(10欄)と、1行目の空欄(工事名・支払日)を消す
    assert d.log.count("KEYS {DEL}") == 4 + 10 + 2


def test_input_too_many_banks_stops(cfg):
    p = next((cfg.root / "data" / "依頼書" / "架空 太郎2").glob("*.xlsx"))
    for i, bank in enumerate(["A銀行", "B銀行", "C銀行"]):
        edit(p, "収支内訳書作成依頼", **{f"C{75 + i}": "架空マンション1100", f"D{75 + i}": bank, f"G{75 + i}": 1000})
    run_batch(cfg)
    d = DryRunDriver()
    res = run(cfg, d, RunOptions(only={"5000000002"}))
    assert res.failed and "画面は2行まで" in res.failed[0][1]
    assert d.log == []                                 # 画面には触っていない
