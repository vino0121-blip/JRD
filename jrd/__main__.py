"""使い方:
  python -m jrd classify                    人ごとの判定 → out/plan.csv
  python -m jrd convert                     取り込み用CSV → out/import_wide.csv, out/import_long.csv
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
    sub.add_parser("classify")
    sub.add_parser("convert")
    sub.add_parser("status")
    g = sub.add_parser("input")
    g.add_argument("--dry-run", action="store_true", help="キーを押さず、押す予定のキーを表示する")
    g.add_argument("--only", nargs="*", help="この顧客コードだけ")
    g.add_argument("--kind", choices=["blue", "shushi"])
    g.add_argument("--carry", choices=["あり", "なし"])
    g.add_argument("--limit", type=int)
    g.add_argument("--keep-going", action="store_true", help="事前チェックで弾かれた人を飛ばして続ける")
    g.add_argument("--skip-save", action="store_true", help="入力だけして保存しない")
    g.add_argument("--retry", nargs="*", default=[], help="前回途中で止まった人をやり直す(画面を確認してから)")
    g.add_argument("--start-delay", type=float, default=5, help="開始前の待ち秒数(その間に達人を前面に)")
    a = ap.parse_args(argv)
    cfg = Config.load(a.config)

    try:
        if a.cmd == "classify":
            from .classify import classify
            print(json.dumps(classify(cfg), ensure_ascii=False, indent=2))
        elif a.cmd == "convert":
            from .convert import convert_all
            print(json.dumps(convert_all(cfg), ensure_ascii=False, indent=2))
        elif a.cmd == "status":
            print(json.dumps(Progress(cfg.out_dir / "progress.jsonl").summary(), ensure_ascii=False, indent=2))
        elif a.cmd == "input":
            return run_input(cfg, a)
    except DataError as e:
        print(f"エラー: {e}", file=sys.stderr)
        return 2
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
        driver = WindowsDriver(cfg.kessan["app"]["window_title_re"], stop)
        print(f"{a.start_delay}秒後に開始します。所得税の達人を前面に出してください。"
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


if __name__ == "__main__":
    sys.exit(main())
