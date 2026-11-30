"""人ごとの判定: 決算書の種類 × 繰り越しの有無 → out/plan.csv

所得税の達人から書き出した「既にいる人の一覧」とExcelを顧客コードで照合する。
氏名が食い違う人・達人にしかいない人・決算書種類が不正な人は警告として出す。
"""
from __future__ import annotations

from .common import Config, DataError, load_people, norm_name, read_csv_auto, to_text, write_csv

PLAN_HEADER = ["顧客コード", "氏名", "Excel行", "決算書種類", "決算書キー", "繰越有無", "処理", "警告"]


def classify(cfg: Config) -> dict:
    _, people = load_people(cfg)
    el = cfg.settings["existing_list"]
    existing = read_csv_auto(cfg.path(el["path"]), el.get("encoding", "auto"))
    ex_by_id: dict[str, dict] = {}
    for r in existing:
        ex_by_id[r[el["id_column"]]] = r

    id_c, name_c, kind_c = cfg.col("id"), cfg.col("name"), cfg.col("kind")
    kinds = cfg.settings["kinds"]
    seen: dict[str, int] = {}
    plan, errors = [], []
    for p in people:
        pid, name = to_text(p.get(id_c)), to_text(p.get(name_c))
        warn = []
        if not pid:
            errors.append([p["_row"], "", name, "顧客コードが空欄"])
            continue
        if pid in seen:
            errors.append([p["_row"], pid, name, f"顧客コードが重複(行{seen[pid]}と)"])
            continue
        seen[pid] = p["_row"]
        kind = to_text(p.get(kind_c))
        key = kinds.get(kind, "")
        if kind and not key:
            errors.append([p["_row"], pid, name, f"決算書種類 '{kind}' は {list(kinds)} のどれでもない"])
            continue
        if not kind:
            warn.append("決算書種類が空欄(決算書の入力なし)")
        ex = ex_by_id.get(pid)
        carry = ex is not None
        if carry and norm_name(ex.get(el["name_column"], "")) != norm_name(name):
            warn.append(f"達人の氏名と違う: 達人='{ex.get(el['name_column'], '')}'")
        plan.append([pid, name, p["_row"], kind, key, "あり" if carry else "なし",
                     "上書き" if carry else "新規作成", " / ".join(warn)])

    only_tatsujin = [[i, r.get(el["name_column"], "")] for i, r in ex_by_id.items() if i not in seen]

    write_csv(cfg, "plan.csv", PLAN_HEADER, plan)
    write_csv(cfg, "plan_errors.csv", ["Excel行", "顧客コード", "氏名", "内容"], errors)
    write_csv(cfg, "only_in_tatsujin.csv", ["顧客コード", "氏名"], only_tatsujin)

    counts: dict[str, int] = {}
    for r in plan:
        k = f"{r[3] or '決算書なし'} × 繰越{r[5]}"
        counts[k] = counts.get(k, 0) + 1
    return {"plan": len(plan), "errors": len(errors), "only_in_tatsujin": len(only_tatsujin),
            "warnings": sum(1 for r in plan if r[7]), "patterns": counts}


def load_plan(cfg: Config) -> list[dict]:
    path = cfg.out_dir / "plan.csv"
    if not path.exists():
        raise DataError("out/plan.csv がありません。先に classify を実行してください")
    return read_csv_auto(path, "utf-8-sig")
