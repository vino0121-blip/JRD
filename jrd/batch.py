"""全員分の一括処理: 依頼書を探す → 読む → 事業者コードを決める → 達人CSVを書く → 一覧と計画を出す。

out/依頼書一覧.csv   1人1行。物件数・金額・警告。まずこれを見る
out/plan.csv         画面入力(決算書)の対象と、繰り越し/新規の判定
out/import/<コード>_<フォルダ名>/*.CSV   達人に取り込むCSV(警告のない人だけ)
out/only_in_tatsujin.csv  達人にいるが依頼書が見つからない人
"""
from __future__ import annotations

from pathlib import Path

from .common import Config, norm_name, read_csv_auto, write_csv
from .irai import find_irai_files, read_irai
from .genka import LIST_HEADER as GENKA_HEADER, plan_assets, write_genka
from .tatsujin import write_all

LIST_HEADER = ["フォルダ", "ファイル", "事業者コード", "コードの決め方", "氏名", "青白", "繰越有無", "物件数",
               "賃貸料", "礼金・更新料", "租税公課", "損害保険料", "修繕費", "借入金利子", "管理費", "交通費・雑費",
               "CSV出力", "警告", "お知らせ"]
PLAN_HEADER = ["顧客コード", "氏名", "決算書キー", "繰越有無", "フォルダ", "ファイル"]


def _code_map(cfg: Config) -> dict[str, str]:
    p = cfg.settings["irai"].get("code_map")
    if not p or not cfg.path(p).exists():
        return {}
    return {r["フォルダ名"]: r["事業者コード"] for r in read_csv_auto(cfg.path(p)) if r.get("事業者コード")}


def run_batch(cfg: Config) -> dict:
    root = cfg.path(cfg.settings["irai"]["root"])
    el = cfg.settings["existing_list"]
    existing = read_csv_auto(cfg.path(el["path"]), el.get("encoding", "auto")) if cfg.path(el["path"]).exists() else []
    ex_codes = {r[el["id_column"]]: r for r in existing}
    by_name: dict[str, list[str]] = {}
    for r in existing:
        by_name.setdefault(norm_name(r[el["name_column"]]), []).append(r[el["id_column"]])
    cmap = _code_map(cfg)

    lst, plan, used_codes, genka_list = [], [], set(), []
    gcfg = cfg.settings.get("genka", {})
    out_import = cfg.out_dir / "import"
    for folder, files in find_irai_files(root).items():
        if len(files) != 1:
            msg = "依頼書が見つからない" if not files else f"依頼書が{len(files)}個ある: " + " / ".join(f.name for f in files)
            lst.append([folder, "", "", "", "", "", "", "", *[""] * 8, "なし", msg, ""])
            continue
        path = files[0]
        try:
            it = read_irai(path, folder)
        except Exception as e:  # 壊れたファイル・ひな形違い
            lst.append([folder, path.name, "", "", "", "", "", "", *[""] * 8, "なし", f"読めない: {e}", ""])
            continue
        warns = list(it.warnings)
        code, how = cmap.get(folder, ""), "対応表"
        if not code:
            hits = by_name.get(norm_name(it.name), [])
            if len(hits) == 1:
                code, how = hits[0], "氏名一致"
            elif len(hits) > 1:
                how = "同姓同名あり"
                warns.append(f"達人に同じ氏名が{len(hits)}人: {', '.join(hits)}(対応表で指定してください)")
            else:
                how = "新規(コード未定)"
        if code and code in used_codes:
            warns.append(f"事業者コード {code} が他のフォルダと重複")
        used_codes.add(code)
        carry = "あり" if code in ex_codes else "なし"
        k = it.kessan_values()
        wrote = "なし"
        if not warns and code:
            try:
                write_all(it, code, out_import)
                wrote = "あり"
            except UnicodeEncodeError as e:
                warns.append(f"Shift_JISで書けない文字 '{e.object[e.start:e.end]}'(外字・機種依存文字)")
        elif not code:
            warns.append("事業者コードが決まらないためCSVを出していない")
        if gcfg:
            assets, report = plan_assets(it, gcfg)
            genka_list.extend(report)
            if assets and code and not warns:
                # 繰越の人は既存の資産コードと重ならないよう、設定の番号から振る
                first = 0 if code not in ex_codes else int(gcfg.get("first_asset_code", 9000))
                write_genka(cfg.out_dir / "減価償却" / f"{code}_{folder}.csv", code, it.name, assets, gcfg, first)
        lst.append([folder, path.name, code, how, it.name, "青色" if it.is_blue else "白色", carry, len(it.bukken),
                    k["賃貸料"], k["礼金・権利金・更新料"], k["租税公課"], k["損害保険料"], k["修繕費"],
                    k["借入金利子"], k["管理費"], k["交通費・雑費"], wrote, " / ".join(warns), " / ".join(it.infos)])
        if code and not warns and it.bukken:
            plan.append([code, it.name, "blue" if it.is_blue else "shushi", carry, folder, str(path)])

    only = [[c, r[el["name_column"]]] for c, r in ex_codes.items() if c not in used_codes]
    write_csv(cfg, "依頼書一覧.csv", LIST_HEADER, lst)
    write_csv(cfg, "plan.csv", PLAN_HEADER, plan)
    write_csv(cfg, "only_in_tatsujin.csv", ["事業者コード", "事業者名"], only)
    write_csv(cfg, "減価償却_新規物件一覧.csv", GENKA_HEADER, genka_list)
    return {"フォルダ数": len(lst), "CSV出力": sum(1 for r in lst if r[16] == "あり"),
            "要確認": sum(1 for r in lst if r[17]), "画面入力の対象": len(plan), "達人にだけいる人": len(only),
            "新規物件": len(genka_list)}
