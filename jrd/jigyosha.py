"""所得税の達人の事業者情報(事業者情報_DATABASE既定_*.CSV)との照合と、新規の人の事業者情報。

照合の順番:
 1. 対応表(フォルダ名 → 事業者コード)にあればそれ
 2. 氏名が1人だけ一致 → その人(生年月日が両方あって違えば警告)
 3. 氏名が複数一致(同姓同名) → 生年月日で1人に絞れればその人
 4. 氏名が一致しない → フリガナ+生年月日で1人に絞れればその人(旧字体・異体字の違い対策)
 5. どれでもない → 新規。既存の最大コードの次から仮コードを振る
"""
from __future__ import annotations

import csv
import datetime as dt
import re
import unicodedata
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

from .common import norm_name, read_csv_auto
from .irai import Irai, _s
from .tatsujin import _phone, _split_zip

# 新規の人の事業者情報で、既存の人のいちばん多い値をそのまま使う列(事務所の決まりの設定)
COPY_COMMON = ["事業者法人個人区分", "業務区分(税務代理)", "業務区分(書類作成)", "業務区分(税務相談)",
               "税理士法第33条の2の書面添付"]


def _kana(s: str) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", s or ""))


def _birth(v) -> str:
    if isinstance(v, dt.datetime):
        v = v.date()
    return v.strftime("%Y%m%d") if isinstance(v, dt.date) else ""


@dataclass
class Match:
    code: str = ""
    how: str = ""
    warns: list[str] = field(default_factory=list)
    infos: list[str] = field(default_factory=list)


class Jigyosha:
    def __init__(self, path: Path, encoding: str = "auto", code_prefix: str = ""):
        self.path = path
        rows = read_csv_auto(path, encoding) if path.exists() else []
        self.header = list(rows[0].keys()) if rows else []
        # 使うのは code_prefix で始まるコードの人だけ(個人の確定申告は「5」から始まる番号)
        self.rows = [r for r in rows if r.get("事業者コード", "").startswith(code_prefix)]
        self.by_code = {r["事業者コード"]: r for r in self.rows}
        self.by_name: dict[str, list[dict]] = {}
        for r in self.rows:
            self.by_name.setdefault(norm_name(r.get("事業者名", "")), []).append(r)

    def match(self, it: Irai, mapped: str = "") -> Match:
        m = Match()
        birth = _birth(it.basic.get("生年月日（和暦）"))
        if mapped:
            m.code, m.how = mapped, "対応表"
        else:
            hits = self.by_name.get(norm_name(it.name), [])
            if len(hits) == 1:
                m.code, m.how = hits[0]["事業者コード"], "氏名一致"
                b = hits[0].get("事業者生年月日", "")
                if birth and b and birth != b:
                    m.warns.append(f"氏名は一致するが生年月日が違う(達人 {b} / 依頼書 {birth})。別人の可能性")
            elif len(hits) > 1:
                same = [h for h in hits if birth and h.get("事業者生年月日") == birth]
                if len(same) == 1:
                    m.code, m.how = same[0]["事業者コード"], "同姓同名を生年月日で特定"
                else:
                    m.how = "同姓同名あり"
                    m.warns.append(f"達人に同じ氏名が{len(hits)}人({', '.join(h['事業者コード'] for h in hits)})"
                                   "。生年月日で絞れないので対応表で指定してください")
            else:
                kana = _kana(f"{_s(it.basic.get('姓（ﾌﾘｶﾞﾅ）'))}{_s(it.basic.get('名（ﾌﾘｶﾞﾅ）'))}")
                cand = [r for r in self.rows if kana and birth and _kana(r.get("事業者名フリガナ", "")) == kana
                        and r.get("事業者生年月日") == birth]
                if len(cand) == 1:
                    m.code, m.how = cand[0]["事業者コード"], "フリガナ+生年月日一致"
                    m.infos.append(f"氏名の字が達人と違う(達人「{cand[0]['事業者名']}」)。旧字体などを確認")
                else:
                    m.how = "新規"
        row = self.by_code.get(m.code)
        if row is not None and m.how == "対応表" and norm_name(row.get("事業者名", "")) != norm_name(it.name):
            kana = _kana(f"{_s(it.basic.get('姓（ﾌﾘｶﾞﾅ）'))}{_s(it.basic.get('名（ﾌﾘｶﾞﾅ）'))}")
            if kana and kana == _kana(row.get("事業者名フリガナ", "")) and birth == row.get("事業者生年月日"):
                m.infos.append(f"氏名の字が達人と違う(達人「{row['事業者名']}」)。旧字体などを確認")
            else:
                m.warns.append(f"対応表のコード {m.code} は達人では別の名前の人。対応表を確認してください")
        if row is not None:
            tat = row.get("事業者青白区分", "")
            mine = "青色" if it.is_blue else "白色"
            if tat and tat != mine:
                m.infos.append(f"青白が達人({tat})と依頼書({mine})で違う")
        elif m.code:
            m.infos.append(f"対応表のコード {m.code} は達人の事業者情報にない(新規扱い)")
        return m

    def next_codes(self, n: int) -> list[str]:
        nums = [int(c) for c in self.by_code if c.isdigit()]
        start = (max(nums) + 1) if nums else 5000000001
        width = max((len(c) for c in self.by_code), default=10)
        return [f"{start + i:0{width}d}" for i in range(n)]

    def common_values(self) -> dict[str, str]:
        out = {}
        for col in COPY_COMMON:
            vals = Counter(r.get(col, "") for r in self.rows if r.get(col))
            if vals:
                out[col] = vals.most_common(1)[0][0]
        return out

    def new_row(self, it: Irai, code: str) -> dict:
        b = it.basic
        zip_, addr = _split_zip(_s(b.get("現住所（郵便番号からご入力ください。）")))
        z1, _, z2 = zip_.partition("-")
        tel = _phone(b.get("連絡先")).split("-")
        tel += [""] * (3 - len(tel))
        kana = f"{_s(b.get('姓（ﾌﾘｶﾞﾅ）'))}　{_s(b.get('名（ﾌﾘｶﾞﾅ）'))}".strip("　")
        rec = {**self.common_values(),
               "事業者コード": code, "事業者名フリガナ": unicodedata.normalize("NFKC", kana).replace(" ", "　"),
               "事業者名": it.name, "事業者青白区分": "青色" if it.is_blue else "白色",
               "事業者郵便番号1": z1, "事業者郵便番号2": z2, "事業者所在地": addr,
               "事業者電話番号1": tel[0], "事業者電話番号2": tel[1], "事業者電話番号3": tel[2],
               "事業者メールアドレス": _s(b.get("メールアドレス")),
               "事業者生年月日": _birth(b.get("生年月日（和暦）")), "事業者職業": _s(b.get("職業")),
               "事業者個人所轄税務署": _s(b.get("提出先の税務署")),
               "個人利用者識別番号": re.sub(r"\D", "", it.etax_id)}
        return {h: rec.get(h, "") for h in self.header}

    def write_new(self, path: Path, rows: list[dict]) -> Path:
        path.parent.mkdir(parents=True, exist_ok=True)
        with open(path, "w", encoding="cp932", errors="strict", newline="") as f:
            w = csv.DictWriter(f, self.header, lineterminator="\r\n")
            w.writeheader()
            w.writerows(rows)
        return path
