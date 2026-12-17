"""画面のキャプチャから、達人の表で今いる行(水色の行)が空かどうかを見る。

達人の表の欄は Ctrl+C でコピーできないので、画面の色で見分ける。
* 今いる行は水色 (225,255,255) で塗られる(灰色の枠つき)
* 字は黒っぽい色。表の縦線は濃い緑 (0,94,70) なので字とは見分けられる
"""
from __future__ import annotations

CURSOR = (225, 255, 255)


def _is_text(p) -> bool:
    r, g, b = p[:3]
    return max(r, g, b) < 90            # 黒い字(緑の線 (0,94,70) は入らない)


def cursor_row(img) -> tuple[int, int, int, int] | None:
    """水色の行の範囲 (左, 上, 右, 下)。見つからなければ None。"""
    im = img.convert("RGB")
    w, h = im.size
    px = im.load()
    rows = []
    for y in range(h):
        n = 0
        for x in range(0, w, 2):
            if px[x, y] == CURSOR:
                n += 1
        rows.append(n)
    best, cur = None, None
    for y, n in enumerate(rows + [0]):       # 水色が横に長く続く行がいちばん多いかたまり
        if n * 2 >= 60:                    # 水色が横に60点以上
            cur = (cur[0], y) if cur else (y, y)
        elif cur:
            if best is None or cur[1] - cur[0] > best[1] - best[0]:
                best = cur
            cur = None
    if best is None:
        return None
    top, bottom = best
    xs = [x for y in range(top, bottom + 1) for x in range(w) if px[x, y] == CURSOR]
    return min(xs), top, max(xs), bottom


def cursor_row_empty(img) -> tuple[bool | None, int]:
    """今いる行が空か。(空ならTrue・字があればFalse・行が見つからなければNone, 字の点の数)"""
    box = cursor_row(img)
    if box is None:
        return None, 0
    im = img.convert("RGB")
    px = im.load()
    l, t, r, b = box
    n = 0
    for x in range(l, r + 1):
        col = [px[x, y] for y in range(t, b + 1)]
        if CURSOR not in col:            # 水色のない縦の列(上に別の画面が重なっているところ)は見ない
            continue
        n += sum(1 for p in col if _is_text(p))
    return n < 5, n
