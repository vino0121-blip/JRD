"""架空データの生成(検証用。実在の人物・住所は含まない)。

python tools/make_dummy.py [--n 20] [--out data]
  data/input.xlsx            申告データ(4パターンが必ず含まれる)
  data/tatsujin_existing.csv 達人に既にいる人の一覧(繰越ありの人)
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import random
from pathlib import Path

from openpyxl import Workbook

KESSAN = ["決算_賃貸料", "決算_礼金", "決算_租税公課", "決算_損害保険料", "決算_修繕費",
          "決算_減価償却費", "決算_借入金利子", "決算_青色控除", "決算_所得金額"]
BASE = ["顧客コード", "氏名", "フリガナ", "生年月日", "郵便番号", "住所", "給与収入", "決算書種類"]
VAR = [f"寄附金{n}_{k}" for n in range(1, 6) for k in ("寄附先", "金額")] + \
      [f"生命保険{n}_{k}" for n in range(1, 6) for k in ("保険会社", "種類", "金額", "新旧")]

SEI = ["架空", "見本", "試験", "仮名", "例示"]
MEI = ["太郎", "花子", "一郎", "次郎", "桜"]


def make(n: int, out: Path, seed: int = 1) -> None:
    rnd = random.Random(seed)
    out.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "申告データ"
    ws.append(BASE + VAR + KESSAN)
    existing = []
    patterns = [("青色", True), ("青色", False), ("収支内訳書", True), ("収支内訳書", False)]
    for i in range(n):
        kind, carry = patterns[i] if i < 4 else (rnd.choice(["青色", "収支内訳書"]), rnd.random() < 0.6)
        code = f"T{i + 1:04d}"
        name = f"{SEI[i % 5]} {MEI[(i // 5) % 5]}{i + 1}"
        row = {"顧客コード": code, "氏名": name, "フリガナ": "カクウ タロウ",
               "生年月日": dt.date(1950 + i % 40, 1 + i % 12, 1 + i % 28), "郵便番号": "000-0000",
               "住所": f"架空県見本市{i + 1}番地", "給与収入": rnd.choice([None, 3_000_000, 5_500_000]),
               "決算書種類": kind}
        for k in range(1, rnd.randint(0, 2) + 1):
            row[f"寄附金{k}_寄附先"] = f"架空市{k}"
            row[f"寄附金{k}_金額"] = rnd.choice([10_000, 30_000, 50_000])
        for k in range(1, rnd.randint(0, 3) + 1):
            row.update({f"生命保険{k}_保険会社": f"架空生命{k}", f"生命保険{k}_種類": "一般",
                        f"生命保険{k}_金額": rnd.choice([60_000, 120_000]), f"生命保険{k}_新旧": "新"})
        inc = rnd.randrange(1_200_000, 6_000_000, 10_000)
        exp = {c: rnd.randrange(0, 400_000, 1_000) for c in KESSAN[2:7]}
        blue = 650_000 if kind == "青色" else 0
        row.update({"決算_賃貸料": inc, "決算_礼金": rnd.choice([0, 100_000]), **exp,
                    "決算_青色控除": blue if kind == "青色" else None})
        row["決算_所得金額"] = row["決算_賃貸料"] + row["決算_礼金"] - sum(exp.values()) - blue
        ws.append([row.get(h) for h in BASE + VAR + KESSAN])
        if carry:
            existing.append({"顧客コード": code, "氏名": name})
    wb.save(out / "input.xlsx")
    with open(out / "tatsujin_existing.csv", "w", encoding="cp932", newline="") as f:
        w = csv.DictWriter(f, ["顧客コード", "氏名"], lineterminator="\r\n")
        w.writeheader()
        w.writerows(existing)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--n", type=int, default=20)
    ap.add_argument("--out", default="data")
    a = ap.parse_args()
    make(a.n, Path(a.out))
    print(f"架空データ {a.n}人分を {a.out}/ に作成しました")
