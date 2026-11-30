"""Excel → 所得税の達人 取り込み用CSV

out/import_wide.csv  1人1行(基本情報など)
out/import_long.csv  1人×1項目で1行(寄附金・生命保険料など人によって違う項目)
out/convert_errors.csv  値が不正で出力しなかった人
out/review_blanks.csv   繰越ありで空欄=前期の値を残すか消すか決まっていない箇所

1人でもエラーがある人は、その人の行を丸ごと出力しない(半端な取り込みを防ぐ)。
"""
from __future__ import annotations

from .classify import load_plan
from .common import (BlankNeedsRule, Config, DataError, csv_value, is_blank, load_people,
                     resolve, to_text, write_csv)


def convert_all(cfg: Config) -> dict:
    _, people = load_people(cfg)
    plan = {r["顧客コード"]: r for r in load_plan(cfg)}
    spec = cfg.import_fields
    wide_spec, long_spec = spec["wide"], spec["long"]

    long_fields: list[str] = []
    for g in long_spec["groups"]:
        for k in g["fields"]:
            if k not in long_fields:
                long_fields.append(k)
    long_header = [long_spec["id_out"], "区分", "連番", *long_fields]

    wide_rows, long_rows, errors, blanks = [], [], [], []
    id_c = cfg.col("id")
    for p in people:
        pid = to_text(p.get(id_c))
        pl = plan.get(pid)
        if pl is None:
            continue  # classify でエラーになった人(plan_errors.csv 参照)
        carry = pl["繰越有無"] == "あり"
        errs: list[str] = []

        def get(column, typ, on_blank=None, required=False):
            if required and is_blank(p.get(column)):
                errs.append(f"{column}: 必須項目が空欄")
                return None
            try:
                return resolve(cfg, p, column, typ, carry, on_blank)
            except BlankNeedsRule as e:
                blanks.append([pid, pl["氏名"], p["_row"], e.column])
                errs.append(str(e))
            except DataError as e:
                errs.append(f"{column}: {e}")
            return None

        w = []
        for f in wide_spec:
            v = get(f["from"], f.get("type", "text"), f.get("on_blank"), f.get("required", False))
            w.append(csv_value(v, f.get("type", "text")))

        lrows = []
        for g in long_spec["groups"]:
            types = g.get("types", {})
            for n in range(1, g["max"] + 1):
                cols = {k: c.format(n=n) for k, c in g["fields"].items()}
                present = [k for k, c in cols.items() if not is_blank(p.get(c))]
                if not present:
                    continue  # この連番は該当なし(縦持ちなので行を作らない)
                missing = [cols[k] for k in cols if k not in present]
                if missing:
                    errs.append(f"{g['category']}{n}: 一部だけ入力されている(空欄: {', '.join(missing)})")
                    continue
                vals = {}
                for k, c in cols.items():
                    # 縦持ちの項目は「行があれば入力」なので、繰越の空欄ルールは適用しない
                    v = get(c, types.get(k, "text"))
                    vals[k] = csv_value(v, types.get(k, "text"))
                lrows.append([pid, g["category"], n, *[vals.get(k, "") for k in long_fields]])

        if errs:
            errors.append([p["_row"], pid, pl["氏名"], " / ".join(errs)])
            continue
        wide_rows.append(w)
        long_rows.extend(lrows)

    def safe_write(name, header, rows):
        try:
            return write_csv(cfg, name, header, rows, for_import=True)
        except UnicodeEncodeError as e:
            bad = e.object[e.start:e.end]
            raise DataError(f"{name}: 文字 '{bad}' が {cfg.settings['output']['encoding']} で書けません"
                            "(外字・機種依存文字の可能性。Excel側で置き換えるか encoding を見直す)") from e

    safe_write("import_wide.csv", [f["out"] for f in wide_spec], wide_rows)
    safe_write("import_long.csv", long_header, long_rows)
    write_csv(cfg, "convert_errors.csv", ["Excel行", "顧客コード", "氏名", "内容"], errors)
    write_csv(cfg, "review_blanks.csv", ["顧客コード", "氏名", "Excel行", "空欄の列"], blanks)

    by_col: dict[str, int] = {}
    for b in blanks:
        by_col[b[3]] = by_col.get(b[3], 0) + 1
    return {"wide": len(wide_rows), "long": len(long_rows), "errors": len(errors),
            "blank_cells": len(blanks), "blank_by_column": by_col}
