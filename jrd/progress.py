"""1人ごとの処理ログ(JSON Lines)。途中で止まっても、完了した人を飛ばして続きから再開できる。"""
from __future__ import annotations

import datetime as dt
import json
from pathlib import Path


# 入力して保存まで終わった状態(再実行時は飛ばす)。unverified = 画面の合計を読めなかったが保存済み
DONE = {"done", "unverified"}
# 画面に触ったが終わっていない状態(再実行前に人の確認が必要)
TOUCHED = {"error", "aborted", "entered_not_saved"}


class Progress:
    def __init__(self, path: Path):
        self.path = path
        self.last: dict[str, dict] = {}
        if path.exists():
            for line in path.read_text(encoding="utf-8").splitlines():
                if line.strip():
                    rec = json.loads(line)
                    self.last[rec["id"]] = rec

    def is_done(self, pid: str) -> bool:
        return self.last.get(pid, {}).get("status") in DONE

    def touched_unfinished(self, pid: str) -> bool:
        return self.last.get(pid, {}).get("status") in TOUCHED

    def record(self, pid: str, status: str, **info) -> None:
        rec = {"time": dt.datetime.now().isoformat(timespec="seconds"), "id": pid, "status": status, **info}
        with open(self.path, "a", encoding="utf-8") as f:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")
            f.flush()
        self.last[pid] = rec

    def summary(self) -> dict[str, int]:
        out: dict[str, int] = {}
        for r in self.last.values():
            out[r["status"]] = out.get(r["status"], 0) + 1
        return out
