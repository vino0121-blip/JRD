"""架空データで、判定 → CSV変換 → 画面入力(ドライラン)を通しで確かめる。"""
import csv
import shutil
import sys
from pathlib import Path

import pytest
import yaml
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))
sys.path.insert(0, str(ROOT))

from make_dummy import make  # noqa: E402

from jrd.classify import classify  # noqa: E402
from jrd.common import CLEAR, KEEP, Config, DataError, resolve, to_yen  # noqa: E402
from jrd.convert import convert_all  # noqa: E402
from jrd.drivers import DryRunDriver  # noqa: E402
from jrd.gui_input import RunOptions, run  # noqa: E402


@pytest.fixture
def cfg(tmp_path):
    shutil.copytree(ROOT / "config", tmp_path / "config")
    make(12, tmp_path / "data")
    return Config.load(tmp_path / "config", tmp_path)


def set_policy(cfg, policy):
    cfg.settings["blank_policy"]["carryover"] = policy


def edit_excel(cfg, code, **values):
    path = cfg.path(cfg.settings["excel"]["path"])
    wb = load_workbook(path)
    ws = wb["申告データ"]
    hdr = [c.value for c in ws[1]]
    for row in ws.iter_rows(min_row=2):
        if row[0].value == code:
            for k, v in values.items():
                row[hdr.index(k)].value = v
    wb.save(path)


def read(cfg, name, enc="utf-8-sig"):
    with open(cfg.out_dir / name, encoding=enc, newline="") as f:
        return list(csv.DictReader(f))


# ------------------------------------------------------------ 値の変換

@pytest.mark.parametrize("v,want", [(1000, 1000), (1000.0, 1000), ("1,000", 1000), ("１，０００円", 1000),
                                    ("△500", -500), ("-500", -500)])
def test_to_yen(v, want):
    assert to_yen(v) == want


@pytest.mark.parametrize("v", ["abc", 10.5, "1.5", True])
def test_to_yen_rejects(v):
    with pytest.raises(DataError):
        to_yen(v)


def test_default_policy_is_keep(cfg):
    assert cfg.settings["blank_policy"]["carryover"] == "keep"
    assert resolve(cfg, {"A": None}, "A", "yen", carryover=True) == KEEP


def test_blank_rules(cfg):
    set_policy(cfg, "error")
    row = {"A": None, "B": "前期", "C": "-", "D": 5}
    assert resolve(cfg, row, "A", "yen", carryover=False) is None
    with pytest.raises(DataError):
        resolve(cfg, row, "A", "yen", carryover=True)          # 既定=error
    assert resolve(cfg, row, "A", "yen", True, on_blank="keep") == KEEP
    assert resolve(cfg, row, "B", "yen", True) == KEEP           # 目印は方針より優先
    assert resolve(cfg, row, "C", "yen", True) == CLEAR
    assert resolve(cfg, row, "D", "yen", True) == 5
    with pytest.raises(DataError):
        resolve(cfg, row, "B", "yen", carryover=False)          # 新規に「前期」はおかしい


# ------------------------------------------------------------ 判定

def test_classify_four_patterns(cfg):
    s = classify(cfg)
    assert s["errors"] == 0
    for p in ["青色 × 繰越あり", "青色 × 繰越なし", "収支内訳書 × 繰越あり", "収支内訳書 × 繰越なし"]:
        assert s["patterns"].get(p, 0) >= 1


def test_classify_detects_problems(cfg):
    edit_excel(cfg, "T0001", 氏名="別人 名前")
    edit_excel(cfg, "T0002", 顧客コード="T0003")   # 重複
    edit_excel(cfg, "T0004", 決算書種類="白色")
    with open(cfg.path("data/tatsujin_existing.csv"), "a", encoding="cp932", newline="") as f:
        f.write("Z9999,達人だけの人\r\n")
    s = classify(cfg)
    assert s["errors"] == 2
    assert s["only_in_tatsujin"] == 1
    plan = {r["顧客コード"]: r for r in read(cfg, "plan.csv")}
    assert "達人の氏名と違う" in plan["T0001"]["警告"]


# ------------------------------------------------------------ CSV変換

def test_convert_holds_undecided_blanks(cfg):
    set_policy(cfg, "error")
    classify(cfg)
    s = convert_all(cfg)
    blanks = read(cfg, "review_blanks.csv")
    assert s["blank_cells"] == len(blanks)
    held = {b["顧客コード"] for b in blanks}
    wide = read(cfg, "import_wide.csv", "cp932")
    assert held.isdisjoint({r["顧客コード"] for r in wide})   # 未決の人は取り込みCSVに出さない


def test_convert_keep_policy(cfg):
    set_policy(cfg, "keep")
    classify(cfg)
    s = convert_all(cfg)
    assert s["errors"] == 0 and s["wide"] == 12
    wide = read(cfg, "import_wide.csv", "cp932")
    assert wide[0]["生年月日"].count("/") == 2


def test_convert_long_format(cfg):
    set_policy(cfg, "keep")
    edit_excel(cfg, "T0005", **{"寄附金1_寄附先": "架空町", "寄附金1_金額": "3,000",
                                "寄附金2_寄附先": None, "寄附金2_金額": None})
    classify(cfg)
    convert_all(cfg)
    rows = [r for r in read(cfg, "import_long.csv", "cp932") if r["顧客コード"] == "T0005" and r["区分"] == "寄附金"]
    assert rows[0]["金額"] == "3000" and rows[0]["連番"] == "1"
    assert all(r["連番"] != "2" for r in rows)


def test_convert_partial_group_is_error(cfg):
    set_policy(cfg, "keep")
    edit_excel(cfg, "T0005", **{"寄附金1_寄附先": "架空町", "寄附金1_金額": None})
    classify(cfg)
    convert_all(cfg)
    errs = read(cfg, "convert_errors.csv")
    assert any(e["顧客コード"] == "T0005" and "一部だけ" in e["内容"] for e in errs)


def test_convert_unencodable_char(cfg):
    set_policy(cfg, "keep")
    edit_excel(cfg, "T0005", 住所="架空県🏠")
    classify(cfg)
    with pytest.raises(DataError, match="書けません"):
        convert_all(cfg)


# ------------------------------------------------------------ 画面入力(ドライラン)

def test_input_dryrun_and_resume(cfg):
    classify(cfg)
    d = DryRunDriver()
    res = run(cfg, d, RunOptions(limit=4))
    assert len(res.unverified) == 4 and not res.failed
    assert d.log.count("KEYS ^s") == 4
    res2 = run(cfg, DryRunDriver(), RunOptions())
    assert res2.skipped_done == 4                       # 続きから再開


def test_input_new_vs_carry_steps(cfg):
    classify(cfg)
    plan = read(cfg, "plan.csv")
    new = next(r["顧客コード"] for r in plan if r["繰越有無"] == "なし")
    old = next(r["顧客コード"] for r in plan if r["繰越有無"] == "あり")
    d1, d2 = DryRunDriver(), DryRunDriver()
    run(cfg, d1, RunOptions(only={new}))
    run(cfg, d2, RunOptions(only={old}))
    assert "KEYS ^n" in d1.log and "KEYS ^o" not in d1.log
    assert "KEYS ^o" in d2.log and "KEYS ^n" not in d2.log


def test_input_total_mismatch_stops(cfg):
    classify(cfg)
    for k in ("blue", "shushi"):
        cfg.kessan[k]["total"]["control"] = {"auto_id": "dummy"}
    res = run(cfg, DryRunDriver(total_reader=lambda pid: 1), RunOptions())
    assert res.aborted and len(res.failed) == 1
    # 途中で止まった人は、--retry なしでは再実行しない
    res2 = run(cfg, DryRunDriver(total_reader=lambda pid: 1), RunOptions())
    assert "--retry" in res2.aborted and not res2.failed


def test_input_total_match_is_done(cfg):
    classify(cfg)
    for k in ("blue", "shushi"):
        cfg.kessan[k]["total"]["control"] = {"auto_id": "dummy"}
    _, people = __import__("jrd.common", fromlist=["load_people"]).load_people(cfg)
    totals = {p["顧客コード"]: f"{p['決算_所得金額']:,}" for p in people}
    res = run(cfg, DryRunDriver(total_reader=totals.get), RunOptions(limit=3))
    assert len(res.done) == 3


def test_input_precheck_blocks_bad_excel(cfg):
    classify(cfg)
    edit_excel(cfg, "T0001", 決算_所得金額=1)
    d = DryRunDriver()
    res = run(cfg, d, RunOptions(only={"T0001"}))
    assert res.failed and "計算が合わない" in res.failed[0][1]
    assert d.log == []                                    # 画面には一切触っていない


def test_input_keep_skips_typing(cfg):
    classify(cfg)
    old = next(r["顧客コード"] for r in read(cfg, "plan.csv") if r["繰越有無"] == "あり")
    edit_excel(cfg, old, 決算_修繕費="前期", 決算_所得金額=None)
    for k in ("blue", "shushi"):
        cfg.kessan[k]["check_sum"] = None
    d = DryRunDriver()
    run(cfg, d, RunOptions(only={old}))
    assert d.log.count("KEYS ^a") == len(cfg.kessan[next(r["決算書キー"] for r in read(cfg, "plan.csv")
                                                        if r["顧客コード"] == old)]["fields"]) - 1


def test_stop_file(cfg, tmp_path):
    classify(cfg)
    stop = tmp_path / "STOP"
    stop.write_text("")
    res = run(cfg, DryRunDriver(stop), RunOptions())
    assert res.aborted and "STOP" in res.aborted


def test_configs_are_valid_yaml():
    for n in ("settings.yaml", "import_fields.yaml", "kessan_fields.yaml"):
        assert yaml.safe_load((ROOT / "config" / n).read_text(encoding="utf-8"))
