"""架空の作成依頼書(Excel)を作る(テスト用。実在の人物・住所は含まない)。

本物と同じセル位置に値を置き、隠しシート「確認用」は本物の計算式(jrd/kakunin_template.json)をそのまま使う。

python tools/make_dummy_irai.py --out data/依頼書 --n 4
  → data/依頼書/<架空の氏名>/<バラバラのファイル名>.xlsx
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import random
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
S1, S2, CHK = "収支内訳書作成依頼", "確定申告書作成依頼", "確認用"


def make_one(path: Path, *, seed: int = 1, blue: bool = True, n_bukken: int = 2, sei: str = "架空",
             mei: str = "太郎") -> dict:
    rnd = random.Random(seed)
    wb = Workbook()
    a = wb.active
    a.title = "確定申告サービス概要"
    s1, s2 = wb.create_sheet(S1), wb.create_sheet(S2)
    chk = wb.create_sheet(CHK)
    chk.sheet_state = "hidden"
    for coord, v in json.loads((ROOT / "jrd" / "kakunin_template.json").read_text(encoding="utf-8")).items():
        chk[coord] = v

    s1["B5"] = "１．確定申告書の作成を依頼"
    s1["B9"] = "２．青色申告" if blue else "１．白色申告"
    s1["A12"] = "【物件情報】"
    for i, h in enumerate(["売主", "所在地", "物件名", "部屋番号", "専有面積", "取得年月", "建物比率", "売却した場合",
                           "築年月", "取得額", "前期末残高", "耐用年数", "貸付割合", "躯体", "設備", "売買代金",
                           "租税公課", "損害保険料", "管理費", "雑費", "即時・一括償却品", "少額資産", "利息の土地割合"]):
        s1.cell(14, 3 + i, h)
    s1["A26"] = "【収入金額】"
    for i, h in enumerate(["物件名", "賃借人名及び賃貸管理会社", "月額賃料", "年間合計賃料", "礼金", "更新料"]):
        s1.cell(28, 3 + i, h)
    s1["A40"] = "【管理費等】"
    for i, h in enumerate(["物件名", "年間管理費、修繕積立金※", "年間賃貸管理手数料"]):
        s1.cell(42, 3 + i, h)
    s1["A54"] = "【租税公課・損害保険】※入力漏れの多い項目になります。"
    for i, h in enumerate(["物件名", "不動産取得税", "固定資産税、都市計画税", "地震保険、火災保険"]):
        s1.cell(57, 3 + i, h)
    s1["A69"] = "【借入金利子】"
    for i, h in enumerate(["物件名", "金融機関名", "当初借入金額", "2025年12月末\n時点残高", "借入金利子"]):
        s1.cell(71, 3 + i, h)
    for i, h in enumerate(["借入金利息\n(年間合計)", "保証料\n(年間合計)", "保険料\n(年間合計)", "その他"]):
        s1.cell(72, 7 + i, h)
    for k in range(10):
        for r in (15, 29, 43, 58, 73):
            s1.cell(r + k, 2, f"物件{k + 1}")
    s1["B83"] = "合計"

    exp = {"rent": 0, "reikin": 0, "tax": 0, "ins": 0, "kanri": 0, "interest": 0}
    for k in range(n_bukken):
        name, room = f"架空マンション{k + 1}", 100 + k
        s1.cell(15 + k, 3, "架空不動産")
        s1.cell(15 + k, 4, f"架空県見本市{k + 1}-1-{room}")
        s1.cell(15 + k, 5, name)
        s1.cell(15 + k, 6, room)
        s1.cell(15 + k, 7, 25.5 + k)
        s1.cell(15 + k, 8, dt.datetime(2020 + k, 4, 1))
        s1.cell(15 + k, 12, "入力不要")
        s1.cell(15 + k, 25, 30)
        monthly = rnd.randrange(80_000, 120_000, 1_000)
        s1.cell(29 + k, 3, f"{name}{room}")
        s1.cell(29 + k, 4, "架空管理")
        s1.cell(29 + k, 5, monthly)
        s1.cell(29 + k, 6, monthly * 12)
        s1.cell(29 + k, 8, 50_000 if k == 0 else None)
        s1.cell(43 + k, 3, f"{name}{room}")
        s1.cell(43 + k, 4, 120_000)
        s1.cell(43 + k, 5, "賃料にて相殺済")
        s1.cell(58 + k, 3, f"{name}{room}")
        s1.cell(58 + k, 5, 60_000)
        s1.cell(58 + k, 6, 15_000)
        s1.cell(73 + k, 3, f"{name}{room}")
        s1.cell(73 + k, 4, "架空銀行")
        s1.cell(73 + k, 5, 20_000_000)
        s1.cell(73 + k, 6, 18_000_000)
        s1.cell(73 + k, 7, 200_000)
        exp["rent"] += monthly * 12
        exp["reikin"] += 50_000 if k == 0 else 0
        exp["tax"] += 60_000
        exp["ins"] += 15_000
        exp["kanri"] += 120_000
        exp["interest"] += 200_000

    s1["A85"] = "【内装・修繕費】"
    s1["C89"], s1["D89"], s1["E89"] = "支払先", "支払日", "金額"
    s1["C90"], s1["E90"] = "架空工務店", 33_000
    s1["D100"], s1["E100"] = "合計", "=SUM(E90:E99)"
    s1["A102"] = "【交通費】"
    for i, h in enumerate(["目的・使途", "支払い先", "支払日", "金額"]):
        s1.cell(105, 3 + i, h)
    s1["B106"], s1["C106"], s1["D106"], s1["E106"], s1["F106"] = 1, "物件見学", "架空鉄道", dt.datetime(2025, 3, 1), 1_200
    s1["E142"], s1["F142"] = "合計", "=SUM(F106:F141)"
    s1["A144"] = "【雑費】"
    for i, h in enumerate(["目的", "支払い先", "相手・取引先", "取引先との関係", "支払日", "金額"]):
        s1.cell(148, 3 + i, h)
    s1["C149"], s1["H149"] = "書籍", 2_000
    s1["G198"], s1["H198"] = "合計", "=SUM(H149:H197)"
    exp["repair"], exp["misc"] = 33_000, 3_200

    for r, (label, v) in enumerate([("署名日", dt.datetime(2026, 2, 1)),
                                    ("現住所（郵便番号からご入力ください。）", "000-0000 架空県見本市1-2-3"),
                                    ("2025年1月1日の住所", None), ("2025年中の引越", "無"),
                                    ("提出先の税務署", "架空"), ("姓", sei), ("名", mei), ("姓（ﾌﾘｶﾞﾅ）", "カクウ"),
                                    ("名（ﾌﾘｶﾞﾅ）", "タロウ"), ("職業", "会社員"), ("メールアドレス", None),
                                    ("連絡先", "携帯"), ("生年月日", dt.datetime(1980, 5, 5))], start=201):
        s1.cell(r, 2, label)
        if v is not None:
            s1.cell(r, 5, v)
    s1["F212"] = "090-0000-0000"

    s2["B10"], s2["M11"], s2["X10"], s2["AJ10"], s2["AU11"] = "給与・賞与", 6_000_000, 4_360_000, 1_200_000, 150_000
    s2["J44"], s2["J45"] = "架空県見本市9-9", "架空商事株式会社"
    for r, (s, m, rel, born) in enumerate([(sei, mei, "本人", dt.datetime(1980, 5, 5)),
                                           (sei, "花子", "配偶者", dt.datetime(1982, 6, 6))], start=59):
        s2.cell(r, 7, s)
        s2.cell(r, 13, m)
        s2.cell(r, 25, rel)
        s2.cell(r, 28, born)
    s2["G81"], s2["O81"], s2["V81"], s2["AD81"] = "架空銀行", "見本支店", "普通", 1234567

    d = wb.create_sheet("寄付金控除(2025")
    d["A3"], d["B3"], d["C3"], d["D3"] = "NO", "支払日\n（領収書記載日）", "寄附先", "寄附金額"
    for i in range(20):
        d.cell(5 + i, 1, i + 1)
    d["B5"], d["C5"], d["D5"] = dt.datetime(2025, 12, 1), "架空県見本市", 30_000
    m = wb.create_sheet("医療費控除(2025)")
    for c, h in zip("ABCDEF", ["NO", "医療を受けた方\nの氏名", "病院・薬局などの所在地・名称",
                               "治療内容・医療品名など", "支払った医療費", "左のうち生命保険や社会保険などで\n補てん"]):
        m[f"{c}3"] = h
    for i in range(20):
        m.cell(5 + i, 1, i + 1)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return exp


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="data/依頼書")
    ap.add_argument("--n", type=int, default=4)
    a = ap.parse_args()
    names = ["2025確定申告依頼書.xlsx", "依頼書(記入済).xlsx", "確定申告_最終版.xlsx", "コピー ～ 依頼書.xlsx"]
    for i in range(a.n):
        mei = f"太郎{i + 1}"
        make_one(Path(a.out) / f"架空 {mei}" / names[i % 4], seed=i, blue=i % 2 == 0, n_bukken=1 + i % 3, mei=mei)
    print(f"架空の依頼書 {a.n}件を {a.out}/ に作成しました")
