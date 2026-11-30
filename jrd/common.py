"""共通処理: 設定読み込み・Excel読み込み・値の変換・空欄ルール・CSV書き出し。"""
from __future__ import annotations

import csv
import datetime as dt
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import yaml
from openpyxl import load_workbook


class DataError(ValueError):
    """Excelの値が不正(その人は処理せず、エラー一覧に出す)。"""


# ---------------------------------------------------------------- 設定

@dataclass
class Config:
    root: Path
    settings: dict
    import_fields: dict
    kessan: dict

    @classmethod
    def load(cls, config_dir: str | Path = "config", root: str | Path = ".") -> "Config":
        d = Path(config_dir)
        read = lambda n: yaml.safe_load((d / n).read_text(encoding="utf-8"))
        return cls(Path(root), read("settings.yaml"), read("import_fields.yaml"), read("kessan_fields.yaml"))

    def path(self, p: str) -> Path:
        p = Path(p)
        return p if p.is_absolute() else self.root / p

    @property
    def out_dir(self) -> Path:
        d = self.path(self.settings["output"]["dir"])
        d.mkdir(parents=True, exist_ok=True)
        return d

    def col(self, key: str) -> str:
        return self.settings["columns"][key]


# ---------------------------------------------------------------- Excel

def read_rows(path: Path, sheet: str, header_row: int = 1) -> tuple[list[str], list[dict]]:
    """1行=1人として dict のリストを返す。'_row' にExcelの行番号を入れる。"""
    wb = load_workbook(path, read_only=True, data_only=True)
    if sheet not in wb.sheetnames:
        raise DataError(f"シート '{sheet}' がありません(あるシート: {wb.sheetnames})")
    it = wb[sheet].iter_rows(min_row=header_row, values_only=True)
    headers = [str(h).strip() if h is not None else "" for h in next(it)]
    dups = {h for h in headers if h and headers.count(h) > 1}
    if dups:
        raise DataError(f"列名が重複しています: {sorted(dups)}")
    rows = []
    for i, r in enumerate(it, start=header_row + 1):
        if all(is_blank(v) for v in r):
            continue
        row = {h: v for h, v in zip(headers, r) if h}
        row["_row"] = i
        rows.append(row)
    wb.close()
    return headers, rows


def load_people(cfg: Config) -> tuple[list[str], list[dict]]:
    x = cfg.settings["excel"]
    return read_rows(cfg.path(x["path"]), x["sheet"], x.get("header_row", 1))


# ---------------------------------------------------------------- 値の変換

def is_blank(v: Any) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


def to_text(v: Any) -> str:
    if is_blank(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)  # 郵便番号・コードが数値で入っている場合
    return str(v).strip()


_YEN_RE = re.compile(r"^-?\d+$")


def to_yen(v: Any) -> int:
    """円(整数)へ。カンマ・全角・'円'・△(マイナス)を許容。小数は端数があればエラー。"""
    if isinstance(v, bool):
        raise DataError(f"金額ではありません: {v!r}")
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        if not v.is_integer():
            raise DataError(f"金額に1円未満の端数があります: {v!r}")
        return int(v)
    s = unicodedata.normalize("NFKC", str(v)).strip().replace(",", "").replace("円", "")
    s = re.sub(r"^[△▲]", "-", s)
    if not _YEN_RE.match(s):
        raise DataError(f"金額として読めません: {v!r}")
    return int(s)


def to_date(v: Any, fmt: str) -> str:
    if isinstance(v, dt.datetime):
        v = v.date()
    if isinstance(v, dt.date):
        return v.strftime(fmt)
    s = unicodedata.normalize("NFKC", str(v)).strip()
    for f in ("%Y/%m/%d", "%Y-%m-%d", "%Y.%m.%d", "%Y%m%d"):
        try:
            return dt.datetime.strptime(s, f).date().strftime(fmt)
        except ValueError:
            pass
    raise DataError(f"日付として読めません: {v!r}")


def convert(v: Any, typ: str, date_fmt: str) -> str | int:
    if typ == "yen":
        return to_yen(v)
    if typ == "date":
        return to_date(v, date_fmt)
    return to_text(v)


# ---------------------------------------------------------------- 空欄ルール

KEEP = "<前期の値を残す>"
CLEAR = "<空欄にする>"


def resolve(cfg: Config, row: dict, column: str, typ: str, carryover: bool,
            on_blank: str | None = None) -> Any:
    """セルの値を、入力すべき値 / KEEP / CLEAR / None(繰越なしの空欄=何もしない) に解決する。

    繰越ありで空欄、かつルールが error のときは DataError(要確認リストに出す)。
    """
    bp = cfg.settings["blank_policy"]
    v = row.get(column)
    if isinstance(v, str) and v.strip() == bp["keep_marker"]:
        if not carryover:
            raise DataError(f"{column}: 新規の人に「{bp['keep_marker']}」は使えません")
        return KEEP
    if isinstance(v, str) and v.strip() == bp["clear_marker"]:
        return CLEAR
    if not is_blank(v):
        return convert(v, typ, cfg.settings["output"]["date_format"])
    if not carryover:
        return None
    rule = on_blank or bp["carryover"]
    if rule == "keep":
        return KEEP
    if rule == "clear":
        return CLEAR
    raise BlankNeedsRule(column)


class BlankNeedsRule(DataError):
    def __init__(self, column: str):
        super().__init__(f"{column}: 繰越ありで空欄(前期の値を残すか消すか未決)")
        self.column = column


def csv_value(v: Any, typ: str) -> str:
    """CSV に書く文字列。KEEP は空欄(=達人側の挙動次第。要確認)、CLEAR は金額なら0。"""
    if v is None or v is KEEP or v == KEEP:
        return ""
    if v == CLEAR:
        return "0" if typ == "yen" else ""
    return str(v)


# ---------------------------------------------------------------- CSV

def write_csv(cfg: Config, name: str, header: list[str], rows: list[list], *, for_import: bool = False) -> Path:
    """for_import=True は達人に取り込ませる形式(設定の文字コード・改行)。それ以外は確認用(Excelで開けるUTF-8 BOM付き)。"""
    o = cfg.settings["output"]
    enc = o["encoding"] if for_import else "utf-8-sig"
    path = cfg.out_dir / name
    with open(path, "w", encoding=enc, errors="strict", newline="") as f:
        w = csv.writer(f, lineterminator=o["newline"] if for_import else "\r\n")
        w.writerow(header)
        w.writerows(rows)
    return path


def read_csv_auto(path: Path, encoding: str = "auto") -> list[dict]:
    encs = ["utf-8-sig", "cp932"] if encoding == "auto" else [encoding]
    last = None
    for e in encs:
        try:
            with open(path, encoding=e, newline="") as f:
                return [{k.strip(): (v or "").strip() for k, v in r.items() if k} for r in csv.DictReader(f)]
        except UnicodeDecodeError as ex:
            last = ex
    raise DataError(f"{path} の文字コードが読めません: {last}")


def norm_name(s: str) -> str:
    """氏名の照合用(全角半角・空白の違いを無視)。"""
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", s or ""))
