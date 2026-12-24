"""税理士情報の一括変更(令和7年分のデータ。繰越の前に、新しい税理士にしておく)。

達人の「開く」で 5 を押すと、5 から始まる人の先頭に行く。1人ずつ:
  開く → (データを開きますか → OK) → 業務メニュー → 基本情報の登録 → 税理士情報タブ
  → F3(税理士一覧)→ 下2回 → Enter → Ctrl+Enter(確定)
次の人は 開く →「保存しますか」→ はい(ステータスはそのまま)→ 下1回 → Enter。
開いたデータは本体の画面の名前([5000000000 氏名 令和 7年分 …])で確かめる。
5 で始まらない人・前の人と同じ人(一覧の最後)が開いたら終わる。
済んだ人は out/税理士変更_記録.csv に書く。途中で止まったら --skip で済んだ人数を飛ばしてやり直す。
"""
from __future__ import annotations

import csv
import datetime as dt
import re

from .common import Config
from .drivers import Abort
from .gui_input import run_steps

LOG = "税理士変更_記録.csv"
TITLE_RE = re.compile(r"\[(\d+)\s.*?(令和|平成)\s*(\d+)年分")


def parse_title(t: str) -> tuple[str, str]:
    """本体の画面の名前から (個人コード, 年分)。読めなければ ("", "")。"""
    m = TITLE_RE.search(t or "")
    return (m.group(1), f"{m.group(2)}{int(m.group(3))}年分") if m else ("", "")


def _log(cfg: Config, code: str, year: str, result: str):
    path = cfg.out_dir / LOG
    new = not path.exists()
    with open(path, "a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, lineterminator="\r\n")
        if new:
            w.writerow(["日時", "個人コード", "年分", "結果"])
        w.writerow([dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), code, year, result])


def _close(driver, z: dict, save: bool):
    run_steps(driver, z["close"], {})
    driver.keys("%y" if save else "%n")              # はい = 保存して閉じる / いいえ = 保存しないで閉じる
    run_steps(driver, z["close_end"], {})


def _open_basic(driver, z: dict, code: str):
    """業務メニューで Enter → 基本情報の登録が出るまで待つ。
    出るのが遅い・後ろに隠れることがあるので、名前がちょうど同じ画面を探して前に出しながら待つ。
    それでも出ず、業務メニューが前にあるまま(Enter が届いていない)なら、もう一度 Enter。"""
    title = z.get("basic_title", "基本情報の登録")
    tries = int(z.get("basic_retry", 2)) + 1
    for n in range(tries):
        run_steps(driver, z["open_basic"], {})
        try:
            driver.wait_title(title, float(z.get("basic_timeout", 30)), True)
            return
        except Abort:
            driver.check_abort()
            if n + 1 >= tries:
                raise Abort(f"{code}: 基本情報の登録の画面が出ません")
            if driver.is_shown(title):          # 出てはいる(前に出せないだけ)→ もう少し待つ
                driver.wait_title(title, 60, True)
                return
            if not driver.is_shown("業務メニュー"):
                raise Abort(f"{code}: 基本情報の登録も業務メニューも見えません。画面を見てください")
            driver.note(f"{code}: 基本情報の登録が出ないので、もう一度 Enter")


def _change(cfg: Config, driver, z: dict, code: str, year: str):
    """基本情報 → 税理士情報タブ → F3 → 下2 → Enter → Ctrl+Enter。
    F3 のあと税理士一覧が出ない(たまにエラーが出る)ときは、Enter → Esc → 保存しないで閉じて、同じ人を開き直す。"""
    for n in range(int(z.get("retry_max", 3)) + 1):
        _open_basic(driver, z, code)
        run_steps(driver, z["change"], {})
        try:
            driver.wait_title(z.get("list_title", "税理士一覧"), float(z.get("list_timeout", 60)), True)
        except Abort:
            driver.check_abort()                   # STOP やマウス左上で止めたときは、そのまま止める
            if n >= int(z.get("retry_max", 3)):
                raise Abort(f"{code}: 税理士一覧が出ません({n + 1}回やり直しました)")
            driver.note(f"{code}: 税理士一覧が出ないので、閉じてやり直します")
            _log(cfg, code, year, "税理士一覧が出ない → やり直し")
            run_steps(driver, z["fail"], {})
            _close(driver, z, save=False)
            run_steps(driver, z["open_same"], {})
            run_steps(driver, z["after_open"], {})
            again, _ = parse_title(driver.app_title())
            if again != code:
                raise Abort(f"{code} を開き直したつもりが、{again or '(読めない)'} が開きました。画面を見てください")
            continue
        run_steps(driver, z["change_tail"], {})
        return


def run_zeirishi(cfg: Config, driver, skip: int = 0, limit: int | None = None, prefix: str = "5") -> dict:
    z = cfg.kessan["zeirishi"]
    done, prev = 0, ""
    first = True
    while limit is None or done < limit:
        if first:
            # 1人目: 開く → 5 → (飛ばす人数だけ下) → Enter
            run_steps(driver, z["open_first"], {"skip": skip})
            if skip:
                driver.keys(f"{{DOWN {skip}}}")
            driver.keys("{ENTER}")
        else:
            run_steps(driver, z["open_next"], {})   # 開く →「保存しますか」→ はい → 下1回 → Enter
        first = False
        run_steps(driver, z["after_open"], {})       # データを開きますか → OK → 業務メニュー
        code, year = parse_title(driver.app_title())
        if not code:
            raise Abort("開いたデータの個人コードが読めません。画面を見てください")
        if not code.startswith(prefix) or code == prev:
            # 一覧の最後まで来た(5 で始まらない人・同じ人がまた開いた)。何も変えずに、保存しないで閉じる
            _close(driver, z, save=False)
            _log(cfg, code, year, "終わり(変えていない)")
            break
        driver.note(f"税理士変更: {code} {year}")
        _change(cfg, driver, z, code, year)
        _log(cfg, code, year, "変更")
        prev = code
        done += 1
    else:
        _close(driver, z, save=True)                 # 人数の上限まで来たら、最後の人を保存して閉じる
    return {"変更した人数": done, "最後の人": prev}
