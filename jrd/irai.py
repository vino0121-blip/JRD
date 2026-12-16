"""作成依頼書(1人1ファイルのExcel)の読み取り。

* ファイル名はバラバラでよい。シート名(収支内訳書作成依頼・確定申告書作成依頼・確認用)で見分ける。
* 隠しシート「確認用」の計算式を「地図」として使い、元のシートの値を直接読む。
  (客が行を足しても、Excelが確認用の参照を自動でずらすので位置ズレに強い。キャッシュ値に頼らない)
* 確認用に載っていない入力(11件目以降の物件、勝手に足した行、合計の下に書いた行)を見つけて警告する。
* 合計は自分で計算し直し、依頼書の合計と違えば警告する。
"""
from __future__ import annotations

import datetime as dt
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

S1 = "収支内訳書作成依頼"
S2 = "確定申告書作成依頼"
CHK = "確認用"
REQUIRED = {S1, S2, CHK}
DONATION_PREFIX = "寄付金控除"
MEDICAL_PREFIX = "医療費控除"

# シート名つきのセル参照。シート名は 'シート'! と シート! のどちらの書き方もある(依頼書によって違う)
_SHEET = r"(?:(?:'([^']+)'|([^\s'!(),=+&\":$]+))!)?"
_CELL = re.compile(_SHEET + r"\$?([A-Z]{1,3})\$?(\d+)")
_RANGE = re.compile(_SHEET + r"\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)")
_SLOT = re.compile(r"^物件\d+$")


class Unsupported(Exception):
    pass


def is_blank(v: Any) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


def num(v: Any) -> float:
    """合計用。空欄・文字(「賃料にて相殺済」など)は0。"""
    if isinstance(v, bool) or v is None:
        return 0
    if isinstance(v, (int, float)):
        return v
    s = str(v).replace(",", "").replace("円", "").strip()
    try:
        return float(s)
    except ValueError:
        return 0


def yen(v: Any) -> int:
    n = num(v)
    return int(round(n))


# ---------------------------------------------------------------- 計算式の評価

class Book:
    def __init__(self, path: Path):
        self.path = path
        self.wf = load_workbook(path)                    # 計算式
        self.wv = load_workbook(path, data_only=True)    # Excelが保存した値(計算式が読めないときの予備)
        self.used: set[tuple[str, str]] = set()          # 確認用から参照された元シートのセル
        self.notes: list[str] = []

    def raw(self, sheet: str, coord: str):
        return self.wf[sheet][coord].value

    def value(self, sheet: str, coord: str, depth: int = 0):
        if depth > 20:
            raise Unsupported("参照が深すぎる")
        if sheet != CHK:
            self.used.add((sheet, coord))
        v = self.raw(sheet, coord)
        if isinstance(v, str) and v.startswith("="):
            try:
                return self.evaluate(sheet, v, depth)
            except Unsupported:
                cached = self.wv[sheet][coord].value
                if cached is None:
                    self.notes.append(f"{sheet}!{coord} の計算式を読めず、保存値もない: {v[:60]}")
                return cached
        return v

    def evaluate(self, sheet: str, formula: str, depth: int):
        body = formula[1:].strip()
        m = re.fullmatch(r"IF\((.+?)=(\"\"|0),\"\",(.+)\)", body, flags=re.S)
        if m:
            body = m.group(3)
        return self._expr(sheet, body, depth)

    def _expr(self, sheet: str, e: str, depth: int):
        e = e.strip()
        m = re.fullmatch(r"SUM\((.+)\)", e)
        if m:
            total = 0
            for part in m.group(1).split(","):
                total += sum(num(v) for v in self._range_values(sheet, part.strip(), depth))
            return total
        if "&" in e:
            return "".join("" if is_blank(v) else str(v) for v in (self._atom(sheet, p, depth) for p in e.split("&")))
        if "+" in e:
            return sum(num(self._atom(sheet, p, depth)) for p in e.split("+"))
        return self._atom(sheet, e, depth)

    def _atom(self, sheet: str, a: str, depth: int):
        a = a.strip()
        if a.startswith('"') and a.endswith('"'):
            return a[1:-1]
        if re.fullmatch(r"-?\d+(\.\d+)?", a):
            return float(a)
        m = _CELL.fullmatch(a)
        if not m:
            raise Unsupported(a)
        return self.value(m.group(1) or m.group(2) or sheet, f"{m.group(3)}{m.group(4)}", depth + 1)

    def _range_values(self, sheet: str, r: str, depth: int):
        m = _RANGE.fullmatch(r)
        if not m:
            return [self._atom(sheet, r, depth)]
        sh = m.group(1) or m.group(2) or sheet
        c1, c2 = column_index_from_string(m.group(3)), column_index_from_string(m.group(5))
        out = []
        for row in range(int(m.group(4)), int(m.group(6)) + 1):
            for col in range(c1, c2 + 1):
                out.append(self.value(sh, f"{get_column_letter(col)}{row}", depth + 1))
        return out

    def chk(self, row: int, col: int):
        return self.value(CHK, f"{get_column_letter(col)}{row}")


# ---------------------------------------------------------------- 依頼書のデータ

@dataclass
class Irai:
    path: Path
    folder: str
    kind_text: str = ""                     # 申込方法(例: 「２．青色申告」)
    bukken: list[dict] = field(default_factory=list)     # 物件情報(枠番号 slot 付き)
    income: list[dict] = field(default_factory=list)     # 収入金額
    costs: list[dict] = field(default_factory=list)      # 租税公課・管理費等
    loans: list[dict] = field(default_factory=list)      # 借入金利子
    repair_total: int = 0                   # 内装・修繕費 合計
    repairs: list[dict] = field(default_factory=list)    # 内装・修繕費の明細(支払先・支払日・金額)
    misc_total: int = 0                     # 交通費・雑費 合計
    travel_total: int = 0                   # そのうち【交通費】の明細の合計(青色は旅費交通費に分ける)
    basic: dict = field(default_factory=dict)            # 署名日〜生年月日
    gensen: dict = field(default_factory=dict)           # 源泉徴収票(1枚目)
    gensen_other: list[dict] = field(default_factory=list)
    family: list[dict] = field(default_factory=list)
    refund: dict = field(default_factory=dict)
    etax_id: str = ""
    yotei: Any = None
    donations: list[dict] = field(default_factory=list)
    medical: list[dict] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)   # あるとその人は止める
    infos: list[str] = field(default_factory=list)      # 止めないが、人の目で見てほしいこと

    @property
    def is_blue(self) -> bool:
        return "青色" in self.kind_text

    @property
    def name(self) -> str:
        return f"{_s(self.basic.get('姓'))}　{_s(self.basic.get('名'))}".strip("　")

    def _purchase(self, col: str) -> float:
        """物件情報の列の合計(購入時の諸費用など)。"""
        return sum(num(b.get(col)) for b in self.bukken)

    def loan_fees(self) -> int:
        """借入金の保証料+保険料(年間)。"""
        return yen(sum(num(ln.get("保証料")) + num(ln.get("保険料")) for ln in self.loans))

    def kessan_tables(self) -> dict[str, list[dict]]:
        """決算書の2ページ目などの「内訳」の表(1行ずつ入力する表)。"""
        by_bank: dict[str, dict] = {}
        for ln in self.loans:
            if not num(ln.get("借入金利息")):
                continue
            bank = _s(ln.get("金融機関名")) or "(金融機関名なし)"
            d = by_bank.setdefault(bank, {"支払先": bank, "期末残高": 0, "利子": 0})
            d["期末残高"] += yen(pick(ln, "{年}年12月末時点残高"))
            d["利子"] += yen(ln.get("借入金利息"))
        loans = [{**d, "算入額": d["利子"]} for d in by_bank.values()]
        repairs = [{"支払先": _s(r.get("支払先")), "工事名": "", "支払日": r.get("支払日"),
                    "金額": yen(r.get("金額")), "算入額": yen(r.get("金額"))} for r in self.repairs]
        return {"借入金利子の内訳": loans, "修繕費の内訳": repairs}

    def loan_bukken(self, ln: dict) -> list[dict]:
        """借入金の行がどの物件のものか。「物件名+部屋番号」で探し、なければ「物件名」だけで探す
        (依頼書によって、借入金の物件名に部屋番号が付いていたりいなかったりする)。空白・全角半角は無視。"""
        key = _nk(_s(ln.get("物件名")))
        if not key:
            return []
        full = [b for b in self.bukken if _nk(_s(b.get("物件名")) + _s(b.get("部屋番号"))) == key]
        return full or [b for b in self.bukken if _nk(_s(b.get("物件名"))) == key]

    def kessan_values(self) -> dict[str, int]:
        """決算書(損益計算書)の画面入力に使う金額。"""
        land_interest = 0.0
        for ln in self.loans:
            hits = self.loan_bukken(ln)
            ratio = land_ratio_of(hits[0]) if hits else 0.0
            land_interest += num(ln.get("借入金利息")) * ratio
        return {
            "賃貸料": yen(sum(num(i.get("年間合計賃料")) for i in self.income)),
            "礼金・権利金・更新料": yen(sum(num(i.get("礼金")) + num(i.get("更新料")) for i in self.income)),
            # 購入した物件の諸費用は、物件情報の4列(租税公課・損害保険料・管理費・雑費)に分けて書かれている
            "租税公課": yen(sum(num(c.get("不動産取得税")) + num(c.get("固都税")) for c in self.costs)
                        + self._purchase("租税公課")),
            "損害保険料": yen(sum(num(c.get("損害保険")) for c in self.costs) + self._purchase("損害保険料")),
            "修繕費": self.repair_total,
            "借入金利子": yen(sum(num(ln.get("借入金利息")) for ln in self.loans)),
            "保証料・保険料等": yen(sum(num(ln.get("保証料")) + num(ln.get("保険料")) + num(ln.get("その他"))
                                   for ln in self.loans)),
            "管理費": yen(sum(num(c.get("管理費、修繕積立金")) + num(c.get("賃貸管理手数料")) for c in self.costs)
                        + self._purchase("管理費")),
            # 白色: 借入金の保証料・保険料と、少額資産(消耗品費)は雑費に入れる(2026-11-30 決定)
            # 青色: 交通費は旅費交通費に分ける(2026-12-16 決定)。交通費以外の雑費の分け方は確認中(今は雑費)
            "交通費・雑費": self.misc_total + yen(self._purchase("雑費"))
                          + (-self.travel_total if self.is_blue
                             else self.loan_fees() + yen(self._purchase("少額資産"))),
            "旅費交通費": self.travel_total if self.is_blue else 0,
            # 青色: 借入金の保証料は支払手数料、保険料はその他の経費(2026-12-15 決定)
            "支払手数料": yen(sum(num(ln.get("保証料")) for ln in self.loans)) if self.is_blue else 0,
            "その他の経費": yen(sum(num(ln.get("保険料")) for ln in self.loans)) if self.is_blue else 0,
            # 少額資産 → 消耗品費(物件情報の「少額資産」列)
            "消耗品費": yen(self._purchase("少額資産")) if self.is_blue else 0,   # 青色は⑭消耗品費の行
            "土地等を取得するための負債の利子": yen(land_interest),
        }


def _s(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def _nk(v: str) -> str:
    """名前の照合用: 全角半角をそろえ、空白を除く。"""
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", v or ""))


def _pct(v) -> float:
    """割合の値。「30%」「３０％」のような文字も読む。"""
    if isinstance(v, str):
        v = unicodedata.normalize("NFKC", v).replace("%", "").strip()
    return num(v)


def _land_ratio(v: float) -> float:
    return v / 100 if v > 1 else v   # 「30」でも「0.3」でも30%とみなす


def land_ratio_of(b: dict) -> float:
    """借入金の利息のうち土地の分の割合。「利息の土地割合」が空欄なら 1 - 建物比率
    (建物比率40%なら土地60%)。どちらも空欄なら50%(2026-12-16 決定)。"""
    r = _land_ratio(_pct(b.get("利息の土地割合")))
    if r:
        return r
    bld = _land_ratio(_pct(b.get("建物比率")))
    return round(1 - bld, 6) if 0 < bld <= 1 else 0.5


# ---------------------------------------------------------------- 確認用シートの読み取り

def _find_row(ws, label: str, start: int = 1) -> int:
    """A列が label で始まる行。label の「{年}」はどの年(4桁)でもよい。"""
    pat = re.compile(re.escape(label).replace(re.escape("{年}"), r"\d{4}"))
    for r in range(start, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if isinstance(a, str) and pat.match(a.strip()):
            return r
    raise KeyError(label)


def pick(d: dict, label: str):
    """見出しに年が入っている項目(「2025年12月末時点残高」など)を、年に関係なく取り出す。label の「{年}」が年。"""
    pat = re.compile("^" + re.escape(label).replace(re.escape("{年}"), r"\d{4}") + "$")
    return next((v for k, v in d.items() if pat.match(k)), None)


def _read_slots(book: Book, title_row: int) -> list[dict]:
    """見出し行の次が列名、その下に「物件1」「物件2」…の枠が並ぶ表を読む。空の枠は飛ばす。"""
    ws = book.wf[CHK]
    hr = title_row + 1
    headers = {}
    for c in range(2, ws.max_column + 1):
        h = ws.cell(hr, c).value
        if isinstance(h, str) and h.strip():
            headers[c] = re.sub(r"\s+", "", h)
    out = []
    r = hr + 1
    while isinstance(ws.cell(r, 1).value, str) and _SLOT.match(ws.cell(r, 1).value.strip()):
        rec = {name: book.chk(r, c) for c, name in headers.items()}
        rec = {k: (None if is_blank(v) else v) for k, v in rec.items()}
        if any(v is not None for k, v in rec.items() if k != "物件名"):
            rec["slot"] = int(ws.cell(r, 1).value.strip()[2:])
            out.append(rec)
        r += 1
    return out


def _read_kv(book: Book, r0: int, r1: int) -> dict:
    ws = book.wf[CHK]
    out = {}
    for r in range(r0, r1 + 1):
        a = ws.cell(r, 1).value
        if not (isinstance(a, str) and a.strip()) or (isinstance(a, str) and a.startswith("=")):
            continue
        key = re.sub(r"\s+", "", a)
        if key in out:
            continue
        out[key] = book.chk(r, 2)
        c = ws.cell(r, 3).value
        if isinstance(c, str) and c.strip() and not c.startswith("="):
            out[key + "_" + re.sub(r"[\s()()]", "", c)] = book.chk(r, 4)
    return out


def read_irai(path: Path, folder: str = "") -> Irai:
    book = Book(path)
    ws = book.wf[CHK]
    it = Irai(path=path, folder=folder or path.parent.name)
    it.kind_text = _s(book.chk(_find_row(ws, "【 申込方法 】"), 2))
    it.bukken = _read_slots(book, _find_row(ws, "【物件情報"))
    it.income = _read_slots(book, _find_row(ws, "【収入金額】"))
    it.costs = _read_slots(book, _find_row(ws, "租税公課、管理費等"))
    it.loans = _read_slots(book, _find_row(ws, "【借入金利子】"))
    it.repair_total = yen(book.chk(_find_row(ws, "【内装・修繕費】") + 1, 2))
    it.misc_total = yen(book.chk(_find_row(ws, "【交通費・雑費】") + 1, 2))
    r_sign = _find_row(ws, "署名日")
    it.basic = _read_kv(book, r_sign, _find_row(ws, "●{年}依頼シート（確定申告書）") - 1)
    r_g = _find_row(ws, "【源泉徴収票】")
    r_go = _find_row(ws, "上記以外の源泉徴収票")
    it.gensen = _read_kv(book, r_g + 1, r_go - 1)
    for r in range(r_go + 2, _find_row(ws, "【扶養控除】")):
        rec = {re.sub(r"\s+", "", ws.cell(r_go + 1, c).value): book.chk(r, c)
               for c in range(1, 8) if isinstance(ws.cell(r_go + 1, c).value, str)}
        if any(not is_blank(v) for v in rec.values()):
            it.gensen_other.append(rec)
    r_f = _find_row(ws, "【扶養控除】")
    fh = {c: re.sub(r"\s+", "", ws.cell(r_f + 1, c).value) for c in range(2, 12)
          if isinstance(ws.cell(r_f + 1, c).value, str)}
    r = r_f + 2
    while not str(ws.cell(r, 1).value or "").startswith("Ⓖ") and r < r_f + 20:
        rec = {name: book.chk(r, c) for c, name in fh.items()}
        if any(not is_blank(v) for v in rec.values()):
            rec["区分"] = _s(ws.cell(r, 1).value)
            it.family.append(rec)
        r += 1
    r_rf = _find_row(ws, "還付金の振込先")
    it.refund = {k: book.chk(r_rf, c) for k, c in (("金融機関名", 2), ("支店名", 3), ("預金種類", 4), ("口座番号", 5))}
    it.etax_id = _s(book.chk(_find_row(ws, "e-TaxID 利用者識別番号"), 2))
    it.yotei = book.chk(_find_row(ws, "予定納税額"), 2)

    for sn in book.wf.sheetnames:
        if sn.startswith(DONATION_PREFIX):
            it.donations = _read_list(book, sn, {"日": "支払日", "寄附先": "寄附先", "金額": "寄附金額"})
        elif sn.startswith(MEDICAL_PREFIX):
            it.medical = _read_list(book, sn, {"氏名": "氏名", "名称": "支払先", "内容": "内容",
                                               "補": "補填", "医療費": "医療費"})
    it.warnings.extend(check_unmapped(book))
    it.warnings.extend(check_totals(book, it))
    it.warnings.extend(book.notes)
    return it


def _read_list(book: Book, sheet: str, keys: dict) -> list[dict]:
    """寄付金・医療費: 「NO」の見出し行の下を、金額の入った行だけ読む。行が足されていても最後まで読む。"""
    ws = book.wf[sheet]
    hr = next(r for r in range(1, 15) if _s(ws.cell(r, 1).value).upper() == "NO")
    cols = {}
    for c in range(2, ws.max_column + 1):
        h = re.sub(r"\s+", "", _s(ws.cell(hr, c).value))
        for kw, name in keys.items():
            if kw in h and name not in cols.values() and not (name == "医療費" and "補" in h):
                cols[c] = name
                break
    amount = next(c for c, n in cols.items() if n in ("寄附金額", "医療費"))
    out = []
    for r in range(hr + 1, ws.max_row + 1):
        rec = {n: book.value(sheet, f"{get_column_letter(c)}{r}") for c, n in cols.items()}
        if num(rec[cols[amount]]) == 0:
            continue
        rec["行"] = r
        out.append(rec)
    return out


# ---------------------------------------------------------------- 取りこぼしの確認

SECTIONS_S1 = ["【物件情報】", "【収入金額】", "【管理費等】", "【租税公課", "【借入金利子】",
               "【内装・修繕費】", "【交通費】", "【雑費】"]
LIST_SECTIONS = {"【内装・修繕費】", "【交通費】", "【雑費】"}   # 明細を自分で合計し直す欄


def _sections(ws) -> list[tuple[str, int, int]]:
    heads = []
    for r in range(1, ws.max_row + 1):
        a = _s(ws.cell(r, 1).value)
        if a.startswith("【"):
            heads.append((a, r))
    sign = next((r for r in range(1, ws.max_row + 1) if _s(ws.cell(r, 2).value).startswith("署名日")), ws.max_row + 1)
    out = []
    for i, (name, r) in enumerate(heads):
        end = heads[i + 1][1] - 1 if i + 1 < len(heads) else sign - 2
        out.append((name, r, end))
    return out


def _header_row(ws, r0: int, r1: int) -> int | None:
    for r in range(r0, r1 + 1):
        vals = [ws.cell(r, c).value for c in range(3, ws.max_column + 1)]
        if sum(1 for v in vals if isinstance(v, str) and v.strip() and not v.startswith("=")) >= 2 \
                and not any(isinstance(v, (int, float)) for v in vals):
            # 2行見出し(借入金利子)は次の行も見出し
            nxt = [ws.cell(r + 1, c).value for c in range(3, ws.max_column + 1)]
            nxt_all = [ws.cell(r + 1, c).value for c in range(2, ws.max_column + 1)]
            if (sum(1 for v in nxt if isinstance(v, str) and v.strip()) >= 2
                    and not any(isinstance(v, (int, float, dt.date)) for v in nxt_all)
                    and not _SLOT.match(_s(ws.cell(r + 1, 2).value))):
                return r + 1
            return r
    return None


def check_unmapped(book: Book) -> list[str]:
    """表の欄(物件・収入・管理費・租税・借入)で、確認用から参照されていない入力を探す。"""
    ws = book.wf[S1]
    out = []
    for name, r0, r1 in _sections(ws):
        if not any(name.startswith(s) for s in SECTIONS_S1) or any(name.startswith(s) for s in LIST_SECTIONS):
            continue
        hr = _header_row(ws, r0 + 1, r1)
        if hr is None:
            continue
        name_cols = {c for c in range(3, ws.max_column + 1)
                     if re.sub(r"\s+", "", _s(ws.cell(hr, c).value)) == "物件名"}  # 物件名は物件情報から引く
        for r in range(hr + 1, r1 + 1):
            label = _s(ws.cell(r, 2).value)
            if label == "合計":
                continue
            for c in range(3, ws.max_column + 1):
                if c in name_cols:
                    continue
                v = ws.cell(r, c).value
                if is_blank(v) or (isinstance(v, str) and (v.startswith("=") or v.strip() in ("入力不要", "賃料にて相殺済"))):
                    continue
                coord = f"{get_column_letter(c)}{r}"
                if (S1, coord) not in book.used:
                    out.append(f"確認用に載っていない入力: {S1}!{coord}({name.split('】')[0].strip('【')} {label})")
    return out


def check_totals(book: Book, it: Irai) -> list[str]:
    """内装・修繕費、交通費、雑費: 明細をすべて足し直し、依頼書の合計と比べる。合計の下に書かれた行も拾う。"""
    ws = book.wf[S1]
    out = []
    sums = {}
    has_misc = False
    for name, r0, r1 in _sections(ws):
        key = next((s for s in LIST_SECTIONS if name.startswith(s)), None)
        if not key:
            continue
        hr = _header_row(ws, r0 + 1, r1)
        amount_col = next((c for c in range(3, ws.max_column + 1) if _s(ws.cell(hr, c).value) == "金額"), None)
        if amount_col is None:
            out.append(f"{name}: 「金額」の列が見つからない")
            continue
        total_row = next((r for r in range(hr + 1, r1 + 1)
                          if any(_s(ws.cell(r, c).value) == "合計" for c in range(2, amount_col))), None)
        heads = {_s(ws.cell(hr, c).value): c for c in range(3, amount_col)}
        s = 0
        for r in range(hr + 1, r1 + 1):
            if r == total_row:
                continue
            if key == "【雑費】" and any(not is_blank(ws.cell(r, c).value) for c in range(3, amount_col + 1)):
                has_misc = True
            v = book.value(S1, f"{get_column_letter(amount_col)}{r}")
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                s += v
                if key == "【内装・修繕費】":
                    it.repairs.append({"支払先": ws.cell(r, heads["支払先"]).value if "支払先" in heads else "",
                                       "支払日": ws.cell(r, heads["支払日"]).value if "支払日" in heads else None,
                                       "金額": v})
                if total_row and r > total_row:
                    out.append(f"{name.strip('【】')}: 合計の下に入力がある({S1}!{get_column_letter(amount_col)}{r})")
        sums[key] = yen(s)
    if "【内装・修繕費】" in sums and sums["【内装・修繕費】"] != it.repair_total:
        out.append(f"内装・修繕費: 明細の合計 {sums['【内装・修繕費】']:,} ≠ 依頼書の合計 {it.repair_total:,}")
    it.travel_total = sums.get("【交通費】", 0)
    for m in it.medical:
        w = sum(2 if unicodedata.east_asian_width(c) in "FWA" else 1 for c in _s(m.get("支払先")))
        if w > 56:
            it.infos.append(f"【要確認】医療費の支払先が長いので途中で切りました(上段・下段で全角28文字まで)")
            break
    if it.is_blue and has_misc:
        # 交通費以外の雑費は、科目を書いてこないので全部雑費に入れる。科目の分け方は人が確認する(2026-12-16 決定)
        it.infos.append("【要確認】交通費以外の雑費の明細があります。全部雑費(⑯)に入れました。科目を分けるか確認してください")
    misc = sums.get("【交通費】", 0) + sums.get("【雑費】", 0)
    if misc != it.misc_total:
        out.append(f"交通費・雑費: 明細の合計 {misc:,} ≠ 依頼書の合計 {it.misc_total:,}")
    if not it.is_blue and it._purchase("少額資産"):
        it.infos.append(f"少額資産(消耗品費) {yen(it._purchase('少額資産')):,}円を雑費に入れました")
    fees = it.loan_fees()
    if it.is_blue:
        guar = yen(sum(num(ln.get("保証料")) for ln in it.loans))
        ins = yen(sum(num(ln.get("保険料")) for ln in it.loans))
        if guar:
            it.infos.append(f"借入金の保証料 {guar:,}円を支払手数料に入れました")
        if ins:
            it.infos.append(f"借入金の保険料 {ins:,}円をその他の経費に入れました")
    elif fees:
        it.infos.append(f"借入金の保証料・保険料 {fees:,}円を雑費に入れました")
    other = yen(sum(num(ln.get("その他")) for ln in it.loans))
    if other:
        it.infos.append(f"借入金の「その他」が {other:,}円あります(どこにも入れていません)")
    for ln in it.loans:
        n = _s(ln.get("物件名"))
        if not n or not num(ln.get("借入金利息")):
            continue
        hits = it.loan_bukken(ln)
        if not hits:
            out.append(f"借入金の物件名「{n}」が物件情報にない(土地割合が使えない)")
        elif len({land_ratio_of(b) for b in hits}) > 1:
            out.append(f"借入金の物件名「{n}」に当たる物件が{len(hits)}つあり、利息の土地割合が違う(どれを使うか決められない)")
        elif not _pct(hits[0].get("利息の土地割合")) and not _pct(hits[0].get("建物比率")):
            it.infos.append(f"【要確認】借入金の物件「{n}」の利息の土地割合も建物比率も空欄なので、"
                            "土地の割合を50%として土地等を取得するための負債の利子を計算しました")
        elif not _pct(hits[0].get("利息の土地割合")):
            it.infos.append(f"借入金の物件「{n}」は利息の土地割合が空欄なので、建物比率から土地の割合"
                            f"{land_ratio_of(hits[0]):.0%}で計算しました")
    return out


# ---------------------------------------------------------------- フォルダの探索

def irai_year(path: Path) -> int | None:
    """依頼書が何年分か(確認用シートの「●2025依頼シート…」の数字)。読めなければ None。"""
    try:
        wb = load_workbook(path, read_only=True)
        try:
            for (a,) in wb[CHK].iter_rows(min_col=1, max_col=1, values_only=True):
                m = re.match(r"●(\d{4})依頼シート", str(a or "").strip())
                if m:
                    return int(m.group(1))
        finally:
            wb.close()
    except Exception:
        pass
    return None


def pick_by_year(files: list[Path], year: int | None) -> tuple[list[Path], str]:
    """同じフォルダに何年分かの依頼書があるとき、year の年の依頼書だけ残す。(残ったもの, お知らせ)"""
    if not year or len(files) <= 1:
        return files, ""
    years = {f: irai_year(f) for f in files}
    hit = [f for f in files if years[f] == year]
    if hit:
        other = [f"{f.name}({years[f]}年)" for f in files if f not in hit]
        return hit, ("ほかの年の依頼書は使わない: " + " / ".join(other)) if other else ""
    return files, ""


def find_irai_files(root: Path, only: list[str] | None = None, depth: int = 1,
                    exclude: tuple[str, ...] = (), groups: dict[str, str] | None = None) -> dict[str, list[Path]]:
    """root の下の「個人名フォルダ」ごとに、依頼書らしいExcelを集める(ファイル名は問わない。中のシートで見分ける)。
    depth:   個人名フォルダが root から何階層目か(1 = すぐ下。2 = 「依頼の種類」フォルダの下)
    exclude: この文字を名前に含むフォルダは見ない(【提出用】など)
    only:    この個人名フォルダだけ見る(ほかのフォルダのExcelは開かない)
    groups:  渡すと {個人名フォルダ: 上の階層のフォルダ名} を入れて返す(依頼の種類の判定用)"""
    def skip(path: Path) -> bool:
        return any(x and x in part for part in path.relative_to(root).parts for x in exclude)

    level = [root]
    for _ in range(depth):
        level = [d for parent in level for d in sorted(parent.iterdir()) if d.is_dir() and not skip(d)]
    people = [d for d in level if not only or d.name in only]
    found: dict[str, list[Path]] = {name: [] for name in (only or [])}
    for d in people:
        found.setdefault(d.name, [])
        if groups is not None and depth > 1:
            groups[d.name] = d.relative_to(root).parts[0]
        for p in sorted(d.rglob("*")):
            if p.suffix.lower() not in (".xlsx", ".xlsm") or p.name.startswith("~$") or skip(p):
                continue
            try:
                wb = load_workbook(p, read_only=True)
                ok = REQUIRED <= set(wb.sheetnames)
                wb.close()
            except Exception:
                ok = False
            if ok:
                found[d.name].append(p)
    return found


# ---------------------------------------------------------------- 和暦

ERAS = [(dt.date(2019, 5, 1), "令和"), (dt.date(1989, 1, 8), "平成"), (dt.date(1926, 12, 25), "昭和"),
        (dt.date(1912, 7, 30), "大正")]


def _to_date(v):
    """日付らしい値を date にする。Excelの日付の数字(45000など)・20260315・2026/3/15・2026-03-15。"""
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        n = int(v)
        if 19000101 <= n <= 21001231:
            try:
                return dt.date(n // 10000, n // 100 % 100, n % 100)
            except ValueError:
                return None
        if 1 <= n <= 80000:
            return dt.date(1899, 12, 30) + dt.timedelta(days=n)
        return None
    t = unicodedata.normalize("NFKC", _s(v))
    if re.fullmatch(r"\d{5}(\.0+)?", t):
        return _to_date(float(t))
    if re.fullmatch(r"\d{8}", t):
        return _to_date(int(t))
    m = re.fullmatch(r"(\d{4})[/\-.年](\d{1,2})[/\-.月](\d{1,2})日?", t)
    if m:
        try:
            return dt.date(*map(int, m.groups()))
        except ValueError:
            return None
    return None


def wareki(v) -> str:
    d = _to_date(v)
    if d is not None:
        v = d
    if not isinstance(v, dt.date):
        return _s(v)
    for start, name in ERAS:
        if v >= start:
            y = v.year - start.year + 1
            return f"{name}{y}年{v.month}月{v.day}日"
    return v.isoformat()
