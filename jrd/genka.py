"""新しく取得した物件を、減価償却の達人に取り込むCSV(試作)。

ルール(2026-11-30 時点):
* 対象: 依頼書の物件情報で、取得年月が申告年(settings の genka.target_year)の物件
* 建物の金額 = 売買代金 × 建物比率
* 躯体と設備の分け方: 依頼書の「躯体」「設備」は割合(%)。入っていればその割合、なければ 6:4
* 耐用年数: 躯体 = 47年(鉄筋コンクリート造の住宅)、設備 = 15年(建物附属設備)
  中古は簡便法(築年月から取得年月までの経過月数で計算)
* 償却方法は定額法。償却率は 1÷耐用年数 を小数第3位に切り上げ(定額法の償却率表と同じ値)
* 事業専用割合 = 貸付割合(空欄・「入力不要」なら100%)

【要確認】建物の資産種類コード、決算書連動先(不動産所得とのつながり)、資産コードの付け方。
不動産の人の書き出し見本で確かめるまでは試作。
"""
from __future__ import annotations

import csv
import datetime as dt
import json
import math
from pathlib import Path

from .irai import Irai, _s, is_blank, num, yen

TEMPLATE = json.loads((Path(__file__).with_name("genka_template.json")).read_text(encoding="utf-8"))
LIST_HEADER = ["フォルダ", "物件", "取得年月", "築年月", "売買代金", "建物比率", "建物の金額", "躯体", "設備",
               "躯体の耐用年数", "設備の耐用年数", "計算", "警告"]


def _pct(v) -> float | None:
    """割合: 「60」「60%」「0.6」のどれでも 0.6 にする。空欄・文字は None。"""
    if is_blank(v) or not num(str(v).replace("%", "").replace("%", "")):
        return None
    n = num(str(v).replace("%", "").replace("%", ""))
    return n / 100 if n > 1 else n


def rate(years: int) -> str:
    return f"{math.ceil(1000 / years) / 1000:.3f}"


def used_life(legal: int, built: dt.date | None, acquired: dt.date) -> tuple[int, str]:
    """中古資産の耐用年数(簡便法)。築年月がなければ新築として法定耐用年数。"""
    if built is None:
        return legal, "築年月なし(新築扱い)"
    months = (acquired.year - built.year) * 12 + (acquired.month - built.month)
    if months < 12:
        return legal, "新築"
    if months >= legal * 12:
        life = int(legal * 0.2)
    else:
        life = (legal * 12 - months + int(months * 0.2)) // 12
    return max(2, life), f"中古(経過{months // 12}年{months % 12}月)"


def _date(v) -> dt.date | None:
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return None


def plan_assets(it: Irai, cfg: dict) -> tuple[list[dict], list[list]]:
    """新規物件ごとに、減価償却の資産(躯体・設備)を作る。"""
    year = int(cfg["target_year"])
    ratio = cfg.get("body_ratio", 0.6)
    assets, report = [], []
    for b in it.bukken:
        acq = _date(b.get("取得年月(和暦)") or b.get("取得年月"))
        if acq is None or acq.year != year:
            continue
        name = f"{_s(b.get('物件名'))}{_s(b.get('部屋番号'))}"
        built = _date(b.get("築年月"))
        warns = []
        price, br = b.get("売買代金"), b.get("建物比率")
        pb, pe = _pct(b.get("躯体")), _pct(b.get("設備"))
        if pb is None and pe is None:
            body_ratio, src = ratio, "6:4(既定)"
        elif pb is not None and pe is not None and abs(pb + pe - 1) > 0.0001:
            body_ratio, src = None, ""
            warns.append(f"躯体{pb * 100:g}%+設備{pe * 100:g}%が100%にならない")
        else:
            body_ratio = pb if pb is not None else 1 - pe
            src = f"依頼書の割合 {body_ratio * 100:g}:{100 - body_ratio * 100:g}"
        building = body = equip = 0
        how = ""
        if not (num(price) and num(br)):
            warns.append("売買代金・建物比率がないので計算できない")
        elif body_ratio is not None:
            r = num(br) / 100 if num(br) > 1 else num(br)
            building = yen(num(price) * r)
            body = yen(building * body_ratio)
            equip = building - body
            how = f"売買代金×建物比率、躯体:設備={src}"
        life_b, kind = used_life(cfg.get("body_life", 47), built, acq)
        life_e, _ = used_life(cfg.get("equip_life", 15), built, acq)
        share = num(b.get("貸付割合")) or 100
        share = share * 100 if share <= 1 else share
        report.append([it.folder, name, acq.isoformat()[:7], built.isoformat()[:7] if built else "", _s(price),
                       _s(br), building, body, equip, life_b, life_e, f"{how} / {kind}", " / ".join(warns)])
        if warns:
            continue
        area = num(b.get("専有面積"))
        assets.append({"資産種類コード": cfg.get("building_code", ""), "資産種類名": "建物", "資産名称": name,
                       "取得年月日": acq, "数量": f"{area:g}" if area else "1", "単位": "㎡" if area else "式",
                       "耐用年数": life_b, "取得価額": body, "事業専用割合": share})
        assets.append({"資産種類コード": "10", "資産種類名": "建物附属設備", "資産名称": f"{name} 設備",
                       "取得年月日": acq, "数量": "1", "単位": "式", "耐用年数": life_e, "取得価額": equip,
                       "事業専用割合": share})
    return assets, report


def write_genka(path: Path, code: str, name: str, assets: list[dict], cfg: dict) -> Path:
    hdr = TEMPLATE["header"]
    idx = {h: i for i, h in enumerate(hdr)}
    year = int(cfg["target_year"])
    lines = [TEMPLATE["version_line"], f"顧問先コード={code}", f"顧問先名称={name}", "法人個人区分=個人",
             f"事業年度開始日={year}0101", f"事業年度終了日={year}1231"]
    rows = []
    for n, a in enumerate(assets):
        row = [""] * len(hdr)
        d = a["取得年月日"].strftime("%Y%m%d")
        vals = {"資産コード": str(int(cfg.get("first_asset_code", 9001)) + n), "資産種類コード": a["資産種類コード"],
                "資産種類名": a["資産種類名"], "償却方法": "定額法", "申告先地域コード": "01",
                "決算書連動先": cfg.get("link", "未指定"), "資産名称": a["資産名称"], "取得年月日": d,
                "供用年月日": d, "数量": a["数量"], "単位": a["単位"], "耐用年数": str(a["耐用年数"]),
                "償却率": rate(a["耐用年数"]), "取得価額": str(a["取得価額"]),
                "事業専用割合(分子)": f"{a['事業専用割合']:g}", "事業専用割合(分母)": "100"}
        for k, v in vals.items():
            row[idx[k]] = v
        rows.append(row)
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="cp932", errors="strict", newline="") as f:
        for ln in lines:
            f.write(ln + "\r\n")
        f.write(";" + ",".join(hdr) + "\r\n")
        csv.writer(f, lineterminator="\r\n").writerows(rows)
    return path
