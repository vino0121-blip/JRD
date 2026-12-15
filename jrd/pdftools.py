"""達人から出したPDFを、手元のPCで分ける(印刷画面のチェックを操作しなくて済むように)。"""
from __future__ import annotations

from pathlib import Path


def split_pages(src: Path, names: list[Path]) -> list[Path]:
    """1ページずつ別のファイルにする(names の数だけ。ページが足りなければ止める)。"""
    from pypdf import PdfReader, PdfWriter
    pages = PdfReader(str(src)).pages
    if len(pages) != len(names):
        raise ValueError(f"{src.name}: {len(pages)}ページある({len(names)}ページのはず)。"
                         "印刷画面の「1,2ページ(3,4ページ)を切り離して印刷」になっているか確認")
    for page, dst in zip(pages, names):
        w = PdfWriter()
        w.add_page(page)
        with open(dst, "wb") as f:
            w.write(f)
    return names


def rest_pages(src: Path, skip: int, dst: Path) -> bool:
    """先頭 skip ページを除いた残りを dst に保存。残りがなければ作らない(=別紙なし)。"""
    from pypdf import PdfReader, PdfWriter
    pages = PdfReader(str(src)).pages
    if len(pages) <= skip:
        return False
    w = PdfWriter()
    for page in pages[skip:]:
        w.add_page(page)
    with open(dst, "wb") as f:
        w.write(f)
    return True
