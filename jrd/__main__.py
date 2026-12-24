"""使い方:
  python -m jrd batch                       依頼書を全部読む → out/依頼書一覧.csv、達人CSV(out/import/)、out/plan.csv
  python -m jrd input --dry-run --limit 4   決算書の画面入力(--dry-run は押すキーを表示するだけ)
  python -m jrd status                      画面入力の進み具合
"""
from __future__ import annotations

import argparse
import json
import sys

from .common import Config, DataError
from .progress import Progress


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass
    ap = argparse.ArgumentParser(prog="python -m jrd", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--config", default="config")
    sub = ap.add_subparsers(dest="cmd", required=True)
    b = sub.add_parser("batch")
    b.add_argument("--only-folder", nargs="*", help="このフォルダ(個人名)だけ処理する(試し運転用)")
    b.add_argument("--year", type=int, help="依頼書の年(例: 2025)。省略時は設定の irai.year")
    sub.add_parser("status")
    w = sub.add_parser("where", help="マウスの位置を、前面の画面の左上からの位置で表示する(クリック位置の確認用)")
    w.add_argument("--seconds", type=int, default=30)
    zr = sub.add_parser("zeirishi", help="令和7年分のデータの税理士情報を、5から始まる人全員、新しい税理士に変える")
    zr.add_argument("--skip", type=int, default=0, help="一覧の先頭から何人飛ばすか(途中で止まったとき、変更済みの人数)")
    zr.add_argument("--limit", type=int, help="何人で止めるか(試し用)")
    zr.add_argument("--dry-run", action="store_true", help="キーを押さず、押す予定のキーを表示する")
    zr.add_argument("--start-delay", type=float, default=5)
    cr = sub.add_parser("checkrow", help="達人の表で今いる行(水色)が空かどうかを、画面のキャプチャで調べる(確認用)")
    cr.add_argument("--seconds", type=int, default=5, help="何秒後に調べるか(そのあいだに達人を前に出す)")
    g = sub.add_parser("input")
    g.add_argument("--dry-run", action="store_true", help="キーを押さず、押す予定のキーを表示する")
    g.add_argument("--only", nargs="*", help="この顧客コードだけ")
    g.add_argument("--kind", choices=["blue", "shushi"])
    g.add_argument("--carry", choices=["あり", "なし"])
    g.add_argument("--limit", type=int)
    g.add_argument("--keep-going", action="store_true", help="事前チェックで弾かれた人を飛ばして続ける")
    g.add_argument("--skip-save", action="store_true", help="入力だけして保存しない")
    g.add_argument("--retry", nargs="*", default=[], help="前回途中で止まった人をやり直す(画面を確認してから)")
    g.add_argument("--start-delay", type=float, default=5, help="開始前の待ち秒数")
    a = ap.parse_args(argv)
    cfg = Config.load(a.config)

    try:
        if a.cmd == "batch":
            from .batch import run_batch
            print(json.dumps(run_batch(cfg, a.only_folder, a.year), ensure_ascii=False, indent=2))
        elif a.cmd == "status":
            print(json.dumps(Progress(cfg.out_dir / "progress.jsonl").summary(), ensure_ascii=False, indent=2))
        elif a.cmd == "where":
            return where(a.seconds)
        elif a.cmd == "zeirishi":
            return run_zeirishi_cmd(cfg, a)
        elif a.cmd == "checkrow":
            return checkrow(cfg, a.seconds)
        elif a.cmd == "input":
            return run_input(cfg, a)
    except DataError as e:
        print(f"エラー: {e}", file=sys.stderr)
        return 2
    return 0


def where(seconds: int) -> int:  # pragma: no cover - Windows 上でのみ動作
    """クリックしたい所にマウスを置くと、設定ファイルに書く位置({click: [x, y]})がわかる。"""
    if sys.platform != "win32":
        print("Windows でのみ使えます", file=sys.stderr)
        return 2
    import ctypes
    import ctypes.wintypes
    import time

    from .drivers import dpi_aware
    dpi_aware()
    u = ctypes.windll.user32
    print(f"{seconds}秒間、1秒ごとに表示します。達人の画面を前に出して、クリックしたい所にマウスを置いてください。")
    for _ in range(seconds):
        time.sleep(1)
        hwnd = u.GetForegroundWindow()
        buf = ctypes.create_unicode_buffer(256)
        u.GetWindowTextW(hwnd, buf, 256)
        rect, pt = ctypes.wintypes.RECT(), ctypes.wintypes.POINT()
        u.GetWindowRect(hwnd, ctypes.byref(rect))
        u.GetCursorPos(ctypes.byref(pt))
        print(f"画面「{buf.value}」  click: [{pt.x - rect.left}, {pt.y - rect.top}], size: [{rect.right - rect.left}, {rect.bottom - rect.top}]")
    return 0


def checkrow(cfg: Config, seconds: int) -> int:  # pragma: no cover - Windows 上でのみ動作
    """前面の画面をキャプチャして、水色の行が空かどうかを表示する。キャプチャは out/checkrow.png に残す。"""
    if sys.platform != "win32":
        print("Windows でのみ使えます", file=sys.stderr)
        return 2
    import time

    from .drivers import capture_front, dpi_aware
    from .screen import cursor_row, cursor_row_empty
    dpi_aware()
    print(f"{seconds}秒後に調べます。達人の決算書の画面を前に出して、調べたい行にカーソルを置いてください。")
    time.sleep(seconds)
    img = capture_front()
    path = cfg.out_dir / "checkrow.png"
    img.save(path)
    empty, n = cursor_row_empty(img)
    box = cursor_row(img)
    if empty is None:
        print(f"水色の行が見つかりません(キャプチャ: {path})")
    else:
        print(f"{'空の行です' if empty else '使っている行です'}(行の位置 {box}、字の点 {n}) キャプチャ: {path}")
    return 0


def run_zeirishi_cmd(cfg: Config, a) -> int:
    import time

    from .drivers import Abort, DryRunDriver, WindowsDriver
    from .zeirishi import run_zeirishi
    stop = cfg.out_dir / "STOP"
    if stop.exists():
        print("out/STOP があります。削除してから実行してください", file=sys.stderr)
        return 2
    if a.dry_run:
        driver = DryRunDriver(stop)
        # 試しでは架空の2人と、一覧の終わり(5で始まらない人)が開いたことにする
        driver.app_titles = [f"所得税の達人(令和07年分版) for Cube － [{c} 架空 令和 7年分 確定(一般) 白色]"
                             for c in ("5000000001", "5000000002", "6000000001")]
    else:
        if sys.platform != "win32":
            print("Windows でのみ使えます(--dry-run は可)", file=sys.stderr)
            return 2
        app = cfg.kessan["app"]
        driver = WindowsDriver(app["window_title_re"], stop, key_pause=float(app.get("key_pause", 0.05)),
                               app_title_re=app.get("app_title_re", "^所得税の達人.*"),
                               step_pause=float(app.get("step_pause", 0.3)))
        print(f"{a.start_delay}秒後に始めます。所得税の達人(令和7年分版)の本体の画面を前に出してください。"
              "止めるときはマウスを画面の左上隅へ。")
        time.sleep(a.start_delay)
    try:
        res = run_zeirishi(cfg, driver, skip=a.skip, limit=a.limit)
    except Abort as e:
        print(f"停止: {e}\n済んだ人は out/税理士変更_記録.csv を見てください。"
              "やり直すときは、画面を確かめてから --skip <済んだ人数> を付けて動かします")
        return 1
    if a.dry_run:
        print("\n".join(driver.log))
    print(json.dumps(res, ensure_ascii=False))
    return 0


def run_input(cfg: Config, a) -> int:
    import time

    from .drivers import DryRunDriver, WindowsDriver
    from .gui_input import RunOptions, run
    stop = cfg.out_dir / "STOP"
    if stop.exists():
        print("out/STOP があります。削除してから実行してください", file=sys.stderr)
        return 2
    if a.dry_run:
        driver = DryRunDriver(stop)
    else:
        if sys.platform != "win32":
            print("画面入力は所得税の達人が入った Windows PC でのみ実行できます(--dry-run は可)", file=sys.stderr)
            return 2
        app = cfg.kessan["app"]
        driver = WindowsDriver(app["window_title_re"], stop, key_pause=float(app.get("key_pause", 0.05)),
                               app_title_re=app.get("app_title_re", "^所得税の達人.*"),
                               step_pause=float(app.get("step_pause", 0.3)))
        print(f"{a.start_delay}秒後に開始します。達人の画面が一番前に来たら入力を始めます。"
              "止めるときはマウスを画面の左上隅へ。")
        time.sleep(a.start_delay)
    opts = RunOptions(only=set(a.only) if a.only else None, kind=a.kind, carry=a.carry, limit=a.limit,
                      keep_going=a.keep_going, skip_save=a.skip_save, retry=set(a.retry),
                      progress_file="progress_dryrun.jsonl" if a.dry_run else "progress.jsonl")
    res = run(cfg, driver, opts)
    if a.dry_run:
        print("\n".join(driver.log))
    print(f"\n完了(合計確認済み) {len(res.done)}人 / 完了(合計未確認) {len(res.unverified)}人 / "
          f"失敗 {len(res.failed)}人 / 前回までに完了 {res.skipped_done}人")
    for pid, msg in res.failed:
        print(f"  × {pid}: {msg}")
    if res.aborted:
        print(f"停止: {res.aborted}")
        return 1
    return 0


def _main_safe() -> int:
    try:
        return main()
    except PermissionError as e:
        print(f"ファイルに書き込めません: {e.filename}")
        print("Excelなどで開いたままになっていないか確認して、閉じてからもう一度実行してください。")
        return 1


if __name__ == "__main__":
    sys.exit(_main_safe())
