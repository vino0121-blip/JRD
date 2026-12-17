"""所得税の達人 取り込み用CSVの作成(1人 × 1種類 = 1ファイル、Shift_JIS)。

形式(達人から書き出した見本に合わせた):
    事業者コード,<コード>
    事業者名,<氏名>
    データ名称,<種類>
    (縦型) 項目名,値 / 1行1項目
    (表型) 列名の行 / 明細行

繰り越しの人の「空欄は前年の値を残す」ルールのため、縦型(基本情報)は値のある項目だけ書く。
"""
from __future__ import annotations

import csv
import re
import unicodedata
from pathlib import Path

from .irai import Irai, _s, is_blank, num, pick, wareki, yen

BASIC = "基本情報"
FAMILY = "家族情報"
RENT_BLUE = "決算書_不動産所得用不動産所得の収入"
RENT_WHITE = "収支内訳書_不動産所得用不動産所得の収入"
GENSEN = "給与所得の源泉徴収票固定項目"
MEDICAL = "医療費に係る領収書等医療費(医療費通知以外)"
DONATION = "寄附金の受領証等特定寄附金"

RENT_COLS = ["行の属性", "貸家貸地等の別", "用途", "不動産の所在地_上段", "不動産の所在地_下段",
             "賃借人住所_氏名_上段", "賃借人住所_氏名_下段", "申告年の期間を自動設定", "賃貸契約期間_自",
             "賃貸契約期間_至", "貸付面積", "賃貸料_月額", "賃貸料_年額", "礼金", "権利金", "更新料",
             "名義書換料等", "保証金_敷金", "計算方法"]
GENSEN_COLS = ["種別", "支払金額", "所得控除の額の合計額", "源泉徴収税額_内書", "源泉徴収税額",
               "社会保険料等の金額_内書", "社会保険料等の金額", "地震保険料の控除額", "住宅借入金等特別控除の額",
               "地震保険料の金額", "新生命保険料の金額", "旧生命保険料の金額", "介護医療保険料の金額",
               "新個人年金保険料の金額", "旧個人年金保険料の金額", "居住開始年月日_1回目",
               "住宅借入金等特別控除区分_1回目", "住宅借入金等特別控除可能額", "居住開始年月日_2回目",
               "住宅借入金等特別控除区分_2回目", "旧長期損害保険料の金額", "支払者_住所_居所_又は所在地",
               "支払者_氏名又は名称", "支払者_電話番号"]
MEDICAL_COLS = ["医療を受けた方の氏名", "病院・薬局などの支払先の名称_上段", "病院・薬局などの支払先の名称_下段",
                "医療費の区分_診療_治療_該当区分", "医療費の区分_介護保険サービス_該当区分",
                "医療費の区分_医薬品購入_該当区分", "医療費の区分_その他の医療費_該当区分",
                "支払った医療費の額", "(4)のうち生命保険や社会保険などで補填される金額"]
DONATION_COLS = ["寄附年月日", "寄附先の所在地", "寄附先の名称", "住民税区分", "金額"]
# 家族情報は73列あるが、依頼書から埋めるのは先頭の一部だけ(残りは空欄のまま)
FAMILY_COLS = ["氏名", "続柄", "生年月日", "年齢", "扶養区分", "障害者区分", "国外居住_該当区分", "非居住者区分",
               "年調適用_該当区分", "別居_該当区分", "退職所得_該当区分", "第二表住宅欄表示_該当区分",
               "退職所得を除いた所得金額"]


def _n(v) -> str:
    """金額: 整数の文字列。空欄は空欄。"""
    return "" if is_blank(v) or (isinstance(v, str) and not re.search(r"\d", v)) else str(yen(v))


def _split_width(text: str, width: int = 28) -> tuple[str, str]:
    """全角14文字(半角28文字)ごとに上段・下段に分ける。入りきらない分は切る。"""
    import unicodedata as ud
    rows, cur, w = [], "", 0
    for ch in text:
        cw = 2 if ud.east_asian_width(ch) in "FWA" else 1
        if w + cw > width:
            rows.append(cur)
            cur, w = "", 0
        cur += ch
        w += cw
    rows.append(cur)
    return rows[0], (rows[1] if len(rows) > 1 else "")


def _area(v) -> str:
    if is_blank(v):
        return ""
    f = num(v)
    return str(int(f)) if float(f).is_integer() else f"{f:g}"


def write_file(path: Path, code: str, name: str, data_name: str, header: list[str] | None,
               rows: list[list[str]]) -> Path:
    width = max(2, len(header) if header else 2)
    pad = lambda r: list(r) + [""] * (width - len(r))
    lines = [pad(["事業者コード", code]), pad(["事業者名", name]), pad(["データ名称", data_name])]
    lines.append(pad(header) if header else ["項目名", "値"])
    lines.extend(pad(r) for r in rows)
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="cp932", errors="strict", newline="") as f:
        csv.writer(f, lineterminator="\r\n").writerows(lines)
    return path


# ---------------------------------------------------------------- 各データ

def _db_basic(r: dict | None) -> dict[str, str]:
    """達人の事業者情報(data/事業者情報.csv)から、基本情報CSVと同じ名前の項目を作る(依頼書が空欄のときに使う)。"""
    if not r:
        return {}
    g = lambda k: _s(r.get(k))
    z = "-".join(x for x in (g("事業者郵便番号1"), g("事業者郵便番号2")) if x)
    tel = "-".join(x for x in (g("事業者電話番号1"), g("事業者電話番号2"), g("事業者電話番号3")) if x)
    birth = g("事業者生年月日")
    if re.fullmatch(r"\d{8}", birth):
        birth = wareki(int(birth))
    return {"提出税務署": g("事業者個人所轄税務署"), "生年月日": birth, "職業": g("事業者職業"), "郵便番号": z,
            "住所_上段": g("事業者所在地"), "電話番号_住所": tel, "メールアドレス": g("事業者メールアドレス"),
            "利用者識別番号": re.sub(r"\D", "", g("個人利用者識別番号"))}


# 基本情報CSVに必ず入れたい項目(取り込むと基本情報が全部入れ直しになるので、空だと達人の値が消える)
BASIC_NEED = ["青白区分", "性別", "提出税務署", "生年月日", "職業", "郵便番号", "住所_上段", "電話番号_住所",
              "金融機関名", "本店_支店名", "預金種類区分", "口座番号"]


def basic_rows(it: Irai, db_row: dict | None = None) -> list[list[str]]:
    b = it.basic
    kv: list[tuple[str, str]] = [("青白区分", "青色" if it.is_blue else "白色")]
    sex = unicodedata.normalize("NFKC", _s(b.get("性別")))
    kv.append(("性別", "女" if sex.startswith("女") else "男"))   # 依頼書が空欄なら男
    zip_, addr = _split_zip(_s(b.get("現住所（郵便番号からご入力ください。）")))
    kv += [("提出税務署", _s(b.get("提出先の税務署"))), ("生年月日", wareki(b.get("生年月日（和暦）"))),
           ("職業", _s(b.get("職業"))), ("郵便番号", zip_), ("住所_上段", addr),
           ("電話番号_住所", _phone(b.get("連絡先"))), ("メールアドレス", _s(b.get("メールアドレス")))]
    _, jan1 = _split_zip(_s(pick(b, "{年}年1月1日の住所（郵便番号からご入力ください。）")))
    kv.append(("1月1日の住所_上段", jan1))
    r = it.refund
    branch = _s(r.get("支店名"))
    kv += [("金融機関名", _s(r.get("金融機関名"))),
           ("本店_支店名", re.sub(r"(本店|支店|出張所)$", "", branch) or branch),
           ("本店_支店区分", next((k for k in ("本店", "支店", "出張所") if branch.endswith(k)), "")),
           ("預金種類区分", _s(r.get("預金種類"))), ("口座番号", _s(r.get("口座番号")))]
    if it.etax_id:
        kv.append(("利用者識別番号", re.sub(r"\D", "", it.etax_id)))
    # 依頼書が空欄の項目は、達人の事業者情報の値を入れる(取り込みで消えないように)
    old = _db_basic(db_row)
    have = {k for k, v in kv if v}
    kv = [(k, v or old.get(k, "")) for k, v in kv]
    kv += [(k, v) for k, v in old.items() if v and k not in have and k not in dict(kv)]
    return [[k, v] for k, v in kv if v]


def basic_blanks(it: Irai, db_row: dict | None = None) -> list[str]:
    """基本情報CSVで空になる、必ず入れたい項目。"""
    got = {k for k, _ in basic_rows(it, db_row)}
    return [k for k in BASIC_NEED if k not in got]


def _split_zip(s: str) -> tuple[str, str]:
    s = unicodedata.normalize("NFKC", s).strip()
    m = re.match(r"〒?\s*(\d{3}-?\d{4})\s*(.*)", s)
    if not m:
        return "", s
    z = m.group(1)
    return (z if "-" in z else f"{z[:3]}-{z[3:]}"), m.group(2).strip()


def _phone(v) -> str:
    s = _s(v)
    m = re.search(r"[\d\-]{10,}", unicodedata.normalize("NFKC", s))
    return m.group(0) if m else ""


def rent_rows(it: Irai, use: str = "住宅用") -> list[list[str]]:
    bk = {b["slot"]: b for b in it.bukken}
    rows = []
    for inc in it.income:
        b = bk.get(inc["slot"], {})
        room = _s(b.get("部屋番号"))
        lower = f"{_s(b.get('物件名'))} {room}".strip()
        rec = {"行の属性": "通常明細行", "貸家貸地等の別": "貸家", "用途": use,
               "不動産の所在地_上段": _s(b.get("所在地")), "不動産の所在地_下段": lower,
               "賃借人住所_氏名_上段": _s(inc.get("賃借人名及び賃貸管理会社")),
               "申告年の期間を自動設定": "該当", "貸付面積": _area(b.get("専有面積")),
               "賃貸料_月額": _n(inc.get("月額賃料")), "賃貸料_年額": _n(inc.get("年間合計賃料")),
               "礼金": _n(inc.get("礼金")), "更新料": _n(inc.get("更新料"))}
        rows.append([rec.get(c, "") for c in RENT_COLS])
    return rows


def family_rows(it: Irai) -> list[list[str]]:
    rows = []
    for f in it.family:
        name = f"{_s(f.get('姓'))}　{_s(f.get('名'))}".strip("　")
        rel = _s(f.get("続柄"))
        rec = {"氏名": name, "続柄": rel, "生年月日": wareki(f.get("生年月日(和暦)")),
               "扶養区分": _s(f.get("扶養区分➋")), "障害者区分": _s(f.get("障碍者区分")) or "一般",
               # 所得0を入れると達人の取り込みでエラーになるので、0は書かない
               "退職所得を除いた所得金額": "" if _n(f.get("所得金額")) == "0" else _n(f.get("所得金額"))}
        rows.append([rec.get(c, "") for c in FAMILY_COLS])
    return rows


def gensen_rows(it: Irai) -> list[list[str]]:
    g = it.gensen
    rows = []
    if not is_blank(g.get("支払金額")):
        rec = {"種別": _s(g.get("種別")), "支払金額": _n(g.get("支払金額")),
               "所得控除の額の合計額": _n(g.get("所得控除の額の合計額")),
               "源泉徴収税額_内書": _n(g.get("源泉徴収税額_内）")), "源泉徴収税額": _n(g.get("源泉徴収税額")),
               "社会保険料等の金額_内書": _n(g.get("社会保険料等の金額_内）")),
               "社会保険料等の金額": _n(g.get("社会保険料等の金額")),
               "地震保険料の控除額": _n(g.get("地震保険料の控除額")),
               "住宅借入金等特別控除の額": _n(g.get("住宅借入金等特別控除の額")),
               "新生命保険料の金額": _n(g.get("新生命保険料の金額")),
               "旧生命保険料の金額": _n(g.get("旧生命保険料の金額")),
               "介護医療保険料の金額": _n(g.get("介護医療保険料の金額")),
               "新個人年金保険料の金額": _n(g.get("新個人年金保険料の金額")),
               "旧個人年金保険料の金額": _n(g.get("旧個人年金保険料の金額")),
               "支払者_住所_居所_又は所在地": _s(g.get("住所（居所）又は所在地")),
               "支払者_氏名又は名称": _s(g.get("氏名又は名称")), "支払者_電話番号": _s(g.get("（電話）"))}
        rows.append([rec.get(c, "") for c in GENSEN_COLS])
    for o in it.gensen_other:
        rec = {"種別": _s(o.get("種別")), "支払金額": _n(o.get("支払金額")),
               "所得控除の額の合計額": _n(o.get("所得控除の額の合計額")), "源泉徴収税額": _n(o.get("徴収税額")),
               "支払者_住所_居所_又は所在地": _s(o.get("支払者の住所(居所)又は所在地")),
               "支払者_氏名又は名称": _s(o.get("支払者の氏名又は名称"))}
        rows.append([rec.get(c, "") for c in GENSEN_COLS])
    return rows


def medical_rows(it: Irai) -> list[list[str]]:
    rows = []
    for m in it.medical:
        kind = _s(m.get("内容"))
        k = ("医薬品購入" if "医薬品" in kind else "介護保険サービス" if "介護" in kind
             else "診療_治療" if ("診療" in kind or "治療" in kind) else "その他の医療費")
        up, low = _split_width(_s(m.get("支払先")))   # 1行は全角14文字まで
        rec = {"医療を受けた方の氏名": _s(m.get("氏名")), "病院・薬局などの支払先の名称_上段": up,
               "病院・薬局などの支払先の名称_下段": low,
               f"医療費の区分_{k}_該当区分": "該当", "支払った医療費の額": _n(m.get("医療費")),
               "(4)のうち生命保険や社会保険などで補填される金額": _n(m.get("補填"))}
        rows.append([rec.get(c, "") for c in MEDICAL_COLS])
    return rows


# 自治体でない寄付先(NPO・公益法人・学校など)にありそうな言葉
_NOT_LOCAL = ("法人", "NPO", "財団", "社団", "学校", "大学", "協会", "基金", "赤十字", "共同募金", "ユニセフ",
              "ユネスコ", "株式会社", "(株)", "(有)", "(公", "(特", "(一", "(学", "(社", "(福", "連盟", "委員会",
              "センター", "病院", "研究所", "機構", "会議所")


def is_local_gov(name: str) -> bool:
    """寄付先が自治体(ふるさと納税など)か。名前が 都・道・府・県・市・区・町・村 で終わり、
    法人などの言葉が入っていないときだけ自治体とみなす(役場・役所・長 は外して見る)。分からないものは自治体でない扱い。"""
    t = re.sub(r"\s+", "", unicodedata.normalize("NFKC", name or ""))
    if not t or any(w in t for w in _NOT_LOCAL):
        return False
    t = re.sub(r"(役場|役所|市長|町長|村長|区長|知事|長)$", "", t)
    return bool(re.search(r"[都道府県市区町村]$", t))


def nonlocal_donations(it: Irai) -> list[str]:
    """自治体でない(と判定した)寄付先の名前。"""
    return [_s(d.get("寄附先")) or "(寄付先が空欄)" for d in it.donations if not is_local_gov(_s(d.get("寄附先")))]


def donation_rows(it: Irai) -> list[list[str]]:
    rows = []
    for d in it.donations:
        rows.append([wareki(d.get("支払日")), "", _s(d.get("寄附先")), "", _n(d.get("寄附金額"))])
    return rows


def write_all(it: Irai, code: str, out_dir: Path, db_row: dict | None = None, basic: bool = True) -> list[Path]:
    """1人分のCSVをまとめて書く。中身のない種類はファイルを作らない。
    basic=False: 基本情報CSVを作らない(空の項目がある人。取り込むとエラーで止まるので、基本情報のインポートをしない)。"""
    name = it.name
    d = out_dir / f"{code or 'コード未定'}_{it.folder}"
    old = d / f"{code}_{BASIC}.CSV"
    if old.exists():
        old.unlink()                       # 前回の基本情報CSVが残っていると取り込んでしまうので消す
    files = [write_file(old, code, name, BASIC, None, basic_rows(it, db_row))] if basic else []
    for data_name, header, rows in [
        (RENT_BLUE if it.is_blue else RENT_WHITE, RENT_COLS, rent_rows(it)),
        (FAMILY, FAMILY_COLS, family_rows(it)),
        (GENSEN, GENSEN_COLS, gensen_rows(it)),
        (MEDICAL, MEDICAL_COLS, medical_rows(it)),
        (DONATION, DONATION_COLS, donation_rows(it)),
    ]:
        if rows:
            files.append(write_file(d / f"{code}_{data_name}.CSV", code, name, data_name, header, rows))
    return files
