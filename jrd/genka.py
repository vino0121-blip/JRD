"""新しく取得した物件の減価償却の計算一覧(所得税の達人の画面に手で入れるときに見る用)。

減価償却の達人からの取り込みは使えない(取り込むと、減価償却の達人に入っていない資産が
所得税の達人から消える。減価償却の達人に登録している人がいないため)。2026-11-30 判明。

ルール:
* 対象: 依頼書の物件情報で、取得年月が申告年(settings の genka.target_year)の物件
* 建物の金額 = 売買代金 × 建物比率
* 躯体と設備の分け方: 依頼書の「躯体」「設備」は割合(%)。入っていればその割合、なければ 6:4
* 「即時・一括償却品」(一括償却資産)と「少額資産」(消耗品費)は、設備の金額から差し引く
* 一括償却資産は、その年に取得した物件の分を全部まとめて1件の資産にする。少額資産は全部まとめて消耗品費
* 耐用年数: 躯体47年・設備15年が基本。中古は簡便法(築年月から取得年月までの経過月数で計算)
* 定額法。償却率は 1÷耐用年数 を小数第3位に切り上げ(定額法の償却率表と同じ値)
* 事業専用割合 = 貸付割合(空欄・「入力不要」なら100%)
* 本年分の償却費 = 取得価額 × 償却率 × 償却月数 ÷ 12 × 事業専用割合(1円未満切り捨て。見本と一致)
* 一括償却資産の本年分 = 取得価額 ÷ 3(月数に関係なく)
"""
from __future__ import annotations

import datetime as dt
import re
import math

from .irai import Irai, _s, is_blank, num, yen

LIST_HEADER = ["フォルダ", "資産の名称", "種類", "数量", "単位", "取得年月", "取得価額", "償却方法", "耐用年数",
               "償却率", "償却月数", "事業専用割合", "本年分の償却費", "計算のもと", "警告"]


def _pct(v) -> float | None:
    """割合: 「60」「60%」「0.6」のどれでも 0.6 にする。空欄・文字は None。"""
    if is_blank(v):
        return None
    n = num(str(v).replace("%", "").replace("%", ""))
    if not n:
        return None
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


NAME_WIDTH = 32   # 名称は全角16文字まで(半角は0.5文字)


def _width(t: str) -> int:
    import unicodedata
    return sum(2 if unicodedata.east_asian_width(c) in "FWA" else 1 for c in t)


_PREFS = ("北海道 青森県 岩手県 宮城県 秋田県 山形県 福島県 茨城県 栃木県 群馬県 埼玉県 千葉県 東京都 神奈川県 "
          "新潟県 富山県 石川県 福井県 山梨県 長野県 岐阜県 静岡県 愛知県 三重県 滋賀県 京都府 大阪府 兵庫県 奈良県 "
          "和歌山県 鳥取県 島根県 岡山県 広島県 山口県 徳島県 香川県 愛媛県 高知県 福岡県 佐賀県 長崎県 熊本県 "
          "大分県 宮崎県 鹿児島県 沖縄県").split()
# 地名っぽいところ: 都道府県名、または漢字2〜4文字 + 市・区・郡・町・村
_PLACE = re.compile("(" + "|".join(_PREFS) + r"|[\u4e00-\u9fff]{2,4}[市区郡町村])")


def _cut_place(base: str) -> str:
    """物件名の地名っぽいところから後ろを切る(先頭が地名のときは切らない)。
    例: グランドメゾン東京都千代田区一番町レジデンス → グランドメゾン"""
    m = _PLACE.search(base)
    return base[:m.start()].strip() if m and m.start() > 0 else base


def fit_name(base: str, room: str = "", suffix: str = "") -> tuple[str, bool]:
    """名称を全角16文字に収める。長いときは、地名っぽいところから後ろを切る。それでも長ければ後ろを切る
    (部屋番号と「　設備」は残す)。(名称, 切ったか)"""
    base = base.strip()
    room_w, suf_w = _width(room), _width(suffix)
    if _width(base) + room_w + suf_w <= NAME_WIDTH:
        return base + room + suffix, False
    base = _cut_place(base)
    if _width(base) + room_w + suf_w <= NAME_WIDTH:
        return base + room + suffix, True
    out = ""
    for c in base:
        if _width(out + c) + room_w + suf_w > NAME_WIDTH:
            break
        out += c
    return out + room + suffix, True


def _date(v) -> dt.date | None:
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return None


def plan_assets(it: Irai, cfg: dict, new_person: bool = False) -> tuple[list[dict], list[list]]:
    """新規物件ごとに、減価償却の資産(躯体・設備・一括償却資産)を計算する。
    new_person: 達人にまだいない人。前は別のところで申告していた人もいるので、取得が昔の物件も一覧に出す
    (償却方法・期首帳簿価額は人が確認する。画面には入れない)。"""
    year = int(cfg["target_year"])
    ratio = cfg.get("body_ratio", 0.6)
    assets, report = [], []
    lump: list[tuple] = []           # 一括償却資産(物件名, 取得日, 金額, 貸付割合)。最後にまとめる
    for b in it.bukken:
        acq = _date(b.get("取得年月(和暦)") or b.get("取得年月"))
        if acq is None:
            if new_person:
                report.append([it.folder, _s(b.get("物件名")), "", "", "", "", "", "", "", "", "", "", "", "",
                               "【要確認】取得年月がない(新規の人)。依頼書を確認"])
            continue
        if acq.year != year:
            if new_person and acq.year < year:
                report.append([it.folder, _s(b.get("物件名")) + _s(b.get("部屋番号")), "", "", "",
                               acq.strftime("%Y-%m"), "", "", "", "", "", "", "", "",
                               f"【要確認】取得が{acq.year}年(前から持っている物件)。償却方法・期首帳簿価額を確認して手で入れる"])
            continue
        same = sum(1 for x in it.bukken if _s(x.get("物件名")) == _s(b.get("物件名")))
        room = _s(b.get("部屋番号")) if same > 1 else ""                    # 同じ建物が2室以上なら部屋番号も
        name, cut = fit_name(_s(b.get("物件名")), room)
        name_e, cut_e = fit_name(_s(b.get("物件名")), room, "　設備")       # 設備は全角空白1つ + 設備
        if cut or cut_e:
            it.infos.append(f"【要確認】物件名が長いので、減価償却の名称を短くしました(地名っぽいところから後ろを切った): {name} / {name_e}")
        built = _date(b.get("築年月"))
        warns = []
        price, br = b.get("売買代金"), b.get("建物比率")
        pb, pe = _pct(b.get("躯体")), _pct(b.get("設備"))
        if pb is None and pe is None:
            body_ratio, src = ratio, f"{int(ratio * 10)}:{10 - int(ratio * 10)}(既定)"
        elif pb is not None and pe is not None and abs(pb + pe - 1) > 0.0001:
            body_ratio, src = None, ""
            warns.append(f"躯体{pb * 100:g}%+設備{pe * 100:g}%が100%にならない")
        else:
            body_ratio = pb if pb is not None else 1 - pe
            src = f"依頼書の割合 {body_ratio * 100:g}:{100 - body_ratio * 100:g}"
        ik, sg = yen(b.get("即時・一括償却品")), yen(b.get("少額資産"))
        building = body = equip = 0
        if not (num(price) and num(br)):
            warns.append("売買代金・建物比率がないので計算できない")
        elif body_ratio is not None:
            r = num(br) / 100 if num(br) > 1 else num(br)
            building = yen(num(price) * r)
            body = yen(building * body_ratio)
            equip = building - body - ik - sg
            if equip < 0:
                warns.append("一括償却資産・少額資産が設備の金額より大きい")
        life_b, kind = used_life(cfg.get("body_life", 47), built, acq)
        life_e, _ = used_life(cfg.get("equip_life", 15), built, acq)
        share = num(b.get("貸付割合")) or 100
        share = share * 100 if share <= 1 else share
        base = (f"売買代金{yen(price):,}×建物比率{_s(br)}=建物{building:,} / 躯体:設備={src}"
                f"{f' / 設備から一括償却{ik:,}・少額{sg:,}を差し引き' if ik or sg else ''} / {kind}")
        if warns:
            report.append([it.folder, name, "", "", "", acq.strftime("%Y-%m"), "", "", "", "", "", "", "", base,
                           " / ".join(warns)])
            continue
        area = num(b.get("専有面積"))
        qty, unit = (f"{area:g}", "㎡") if area else ("1", "式")
        months = 12 - acq.month + 1
        rows = [[it.folder, kname, kind_name, qty, unit, acq.strftime("%Y-%m"), cost, "定額法", life, rate(life),
                 months, f"{share:g}", int(cost * float(rate(life)) * months / 12 * share / 100), base, ""]
                for kind_name, kname, cost, life in (("建物", name, body, life_b),
                                                      ("建物附属設備", name_e, equip, life_e))]
        if ik:
            lump.append((name, acq, ik, share))
        for row in rows:
            report.append(row)
            assets.append(dict(zip(LIST_HEADER, row)))
    # 一括償却資産は、その年の分を全部まとめて1件にする(物件が2件以上ある人もいる)
    if lump:
        total = sum(x[2] for x in lump)
        shares = {x[3] for x in lump}
        share = lump[0][3] if len(shares) == 1 else 100
        last = max(x[1] for x in lump)
        base = "一括償却資産のまとめ: " + " + ".join(f"{n} {v:,}" for n, _, v, _ in lump)
        warn = "" if len(shares) == 1 else "【要確認】物件ごとに貸付割合が違う(100%で計算)"
        row = [it.folder, "一括償却資産", "一括償却資産", "1", "式", last.strftime("%Y-%m"), total,
               "一括償却(3年)", 3, "", "", f"{share:g}", int(total / 3 * share / 100), base, warn]
        report.append(row)
        assets.append(dict(zip(LIST_HEADER, row)))
    return assets, report
