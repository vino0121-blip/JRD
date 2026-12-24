"""キー操作の送り先。

DryRunDriver   : 実際には何も押さず、押すはずのキーを記録する(Linux/Macでも動く。検証用)
WindowsDriver  : pywinauto で所得税の達人にキーを送る(Windowsの達人PCでのみ)

安全装置(WindowsDriver):
  * キーを送る前に毎回、前面ウィンドウが達人かを確認。違えば即停止(他のアプリへの誤入力を防ぐ)
  * マウスを画面の左上隅に動かすと停止
  * out/STOP というファイルを置くと、次の項目で停止
"""
from __future__ import annotations

import re
import time
from pathlib import Path


class Abort(RuntimeError):
    """利用者による停止・安全装置による停止。"""


def escape_keys(text: str) -> str:
    """send_keys の特殊文字(+^%~(){}[])を文字として送るためのエスケープ。"""
    return re.sub(r"([+^%~(){}\[\]])", r"{\1}", text)


class DryRunDriver:
    def __init__(self, stop_file: Path | None = None, total_reader=None, copied: list | None = None):
        self.log: list[str] = []
        self.stop_file = stop_file
        self.total_reader = total_reader  # テスト用: (person_id) -> int|None
        self.copied = list(copied or [])  # テスト用: Ctrl+C で読める値(順に返す)。なければ None(読めない)

    def copy_value(self):
        self.log.append("COPY")
        return self.copied.pop(0) if self.copied else None

    def check_abort(self):
        if self.stop_file and self.stop_file.exists():
            raise Abort("STOP ファイルがあるため停止")

    def keys(self, keys: str):
        self.check_abort()
        self.log.append(f"KEYS {keys}")

    def type(self, text: str):
        self.check_abort()
        self.log.append(f"TYPE {text}")

    def wait(self, sec: float):
        self.log.append(f"WAIT {sec}")

    def note(self, msg: str):
        pass

    def stop(self, msg: str):
        self.log.append(f"STOP {msg}")   # 試し(--dry-run)では止めずに先の手順も見せる

    def expect_title(self, part: str):
        self.log.append(f"EXPECT_TITLE {part}")

    def wait_title(self, part: str, timeout: float = 10, exact: bool = False):
        self.log.append(f"WAIT_TITLE {part}")
        # 試し用: fail_titles に入れた画面は、1回ずつ「出なかった」ことにする
        if part in getattr(self, "fail_titles", []):
            self.fail_titles.remove(part)
            raise Abort(f"「{part}」の画面が出ません")

    def title_is(self, title: str) -> bool:
        self.log.append(f"IF_TITLE {title}")
        return False

    def read_control(self, spec: dict | None, pid: str = "") -> str | None:
        if self.total_reader:
            v = self.total_reader(pid)
            return None if v is None else str(v)
        return None

    def screenshot(self, path: Path):
        self.log.append(f"SCREENSHOT {path.name}")

    def save_pdf(self, path: Path, dialog_title: str = "名前を付けて保存", timeout: float = 60):
        self.log.append(f"SAVE_PDF {path}")

    def click(self, x: int, y: int, size=None):
        self.check_abort()
        self.log.append(f"CLICK {x},{y}")

    def click_title(self):
        self.check_abort()
        self.log.append("CLICK_TITLE")

    def wait_stable(self, title: str, seconds: float = 3, timeout: float = 120, blockers=()):
        self.log.append(f"WAIT_STABLE {title}")

    def is_shown(self, title: str) -> bool:
        self.log.append(f"IS_SHOWN {title}")
        return title in getattr(self, "shown", ())   # 試し用: shown に入れた画面は見えていることにする

    def paste(self, text: str):
        self.check_abort()
        self.log.append(f"PASTE {text}")

    def row_empty(self):
        """試しでは rows に並べた値を順に返す(なければ「空」)。"""
        v = self.rows.pop(0) if getattr(self, "rows", None) else True
        self.log.append(f"ROW_EMPTY {v}")
        return v

    def front_app(self, part: str = "for Cube"):
        self.check_abort()
        self.log.append("FRONT_APP")

    def app_title(self) -> str:
        """試しでは app_titles に並べた名前を順に返す。"""
        t = self.app_titles.pop(0) if getattr(self, "app_titles", None) else ""
        self.log.append(f"APP_TITLE {t}")
        return t

    def split_pdf(self, src: Path, names: list[Path], delete_src: bool = False):
        self.log.append(f"SPLIT_PDF {src.name} -> {', '.join(n.name for n in names)}")

    def rest_pdf(self, src: Path, skip: int, dst: Path, delete_src: bool = False):
        self.log.append(f"REST_PDF {src.name} -{skip} -> {dst.name}")

    def ensure_app(self, launch: dict) -> bool:
        """達人を開いて前面に出す(練習運転では記録だけ)。開いたとき True。"""
        self.log.append("LAUNCH 所得税の達人")
        return True


def capture_front():  # pragma: no cover - Windows 上でのみ動作
    """前面の画面をキャプチャする(PIL の画像)。"""
    import ctypes
    import ctypes.wintypes
    from PIL import ImageGrab
    u = ctypes.windll.user32
    rect = ctypes.wintypes.RECT()
    u.GetWindowRect(u.GetForegroundWindow(), ctypes.byref(rect))
    return ImageGrab.grab(bbox=(rect.left, rect.top, rect.right, rect.bottom), all_screens=True)


def client_path(p) -> str:
    """手元のフォルダを、Citrix(達人)側から見た名前にする。C:\\Users\\... → \\\\Client\\C$\\Users\\..."""
    s = str(p).replace("/", "\\")
    if len(s) >= 2 and s[1] == ":":
        return "\\\\Client\\" + s[0].upper() + "$" + s[2:]
    return s


def strip_remote(title: str) -> str:
    """Citrix の画面は名前の後ろに「 - \\リモート」などが付くので外す。"""
    return re.sub(r"\s+-\s+\\+[^\\]*$", "", title or "")


class WindowsDriver:  # pragma: no cover - Windows 上でのみ動作
    def __init__(self, window_title_re: str, stop_file: Path, key_pause: float = 0.02,
                 app_title_re: str = "^所得税の達人.*", step_pause: float = 0.3):
        import ctypes
        import ctypes.wintypes
        dpi_aware()

        from pywinauto import Desktop, keyboard
        self._keyboard = keyboard
        self._user32 = ctypes.windll.user32
        self._ctypes = ctypes
        self.title_re = re.compile(window_title_re)
        self.app_re = re.compile(app_title_re)
        self.stop_file = stop_file
        self.key_pause = key_pause
        self.step_pause = step_pause   # 1回キーを送るごとの待ち(速すぎると Citrix で取りこぼすため)
        self._desktop = Desktop(backend="uia")
        # 動きの記録(どこで止まったか調べる用)。打った文字そのものは書かない
        self._logf = open(Path(stop_file).parent / "input_log.txt", "a", encoding="utf-8")
        self._app_pid = None
        self._pid_tried = 0.0

    def _log(self, what: str):
        try:
            self._logf.write(f"{time.strftime('%H:%M:%S')} {what}  [前面: '{self._raw_title()}']\n")
            self._logf.flush()
        except Exception:
            pass

    def _raw_title(self) -> str:
        hwnd = self._user32.GetForegroundWindow()
        n = self._user32.GetWindowTextLengthW(hwnd)
        buf = self._ctypes.create_unicode_buffer(n + 1)
        self._user32.GetWindowTextW(hwnd, buf, n + 1)
        return buf.value

    def _foreground_title(self) -> str:
        return strip_remote(self._raw_title())

    def _front_pid(self) -> int:
        pid = self._ctypes.wintypes.DWORD()
        self._user32.GetWindowThreadProcessId(self._user32.GetForegroundWindow(), self._ctypes.byref(pid))
        return pid.value

    def _same_process_as_app(self) -> bool:
        if not self._app_pid and time.time() - self._pid_tried > 5:   # 探すのは遅いので5秒に1回まで
            self._pid_tried = time.time()
            try:
                win = self._find_window()
                self._app_pid = win.process_id() if win is not None else None
            except Exception:
                self._app_pid = None
        return bool(self._app_pid) and self._front_pid() == self._app_pid

    def _front_ok(self) -> bool:
        ok = self._front_ok_inner()
        if ok:
            self._last_hwnd = self._user32.GetForegroundWindow()
        return ok

    def _front_ok_inner(self) -> bool:
        """前面が達人の画面か。名前に「所得税の達人」が入っているか、名前が一覧にあるか、Citrix の画面(名前の後ろに「 - \\リモート」)なら達人とみなす
        (Citrix で動いているのは達人だけ。手元の Excel やブラウザには付かない)。"""
        if self._same_process_as_app():
            return True   # メニューなど名前のない画面でも、達人と同じプログラム(Citrix)の画面ならよい
        raw = self._raw_title()
        return ("所得税の達人" in raw or bool(self.title_re.match(strip_remote(raw)))
                or strip_remote(raw) != raw)

    def check_abort(self):
        if self.stop_file.exists():
            raise Abort("STOP ファイルがあるため停止")
        pt = self._ctypes.wintypes.POINT()
        self._user32.GetCursorPos(self._ctypes.byref(pt))
        if pt.x <= 2 and pt.y <= 2:
            raise Abort("マウスが左上隅にあるため停止")
        end = time.time() + 2   # 画面が切り替わる途中は一瞬ほかの画面になることがあるので、少し待つ
        while not self._front_ok():
            if time.time() > end:
                self._recover()
                break
            time.sleep(0.2)

    def _recover(self):
        """復帰処理: 別の窓(更新のお知らせなど)が前に出たら、さっきまでの達人の画面を前に戻して続ける。
        戻せないときは、人が達人を前に出すまで待つ(そのあいだキーは送らない)。"""
        self._log(f"別の窓が前に出た: '{self._raw_title()}'")
        for _ in range(3):
            self._bring_back()
            time.sleep(1.0)
            if self._front_ok():
                self._log("達人を前に戻した")
                time.sleep(1.0)
                return
        self.wait_front()
        self._log("達人が前に戻った")

    def _bring_back(self):
        hwnd = getattr(self, "_last_hwnd", None)
        if not hwnd or not self._user32.IsWindow(hwnd):
            win = self._find_window()
            hwnd = win.handle if win is not None else None
        if not hwnd:
            return
        try:
            # Windows は別のプログラムが前に出るのを嫌うので、Alt を1回押してから前に出す
            self._user32.keybd_event(0x12, 0, 0, 0)
            self._user32.keybd_event(0x12, 0, 2, 0)
            if self._user32.IsIconic(hwnd):
                self._user32.ShowWindow(hwnd, 9)
            self._user32.SetForegroundWindow(hwnd)
        except Exception:
            pass

    def _title_of(self, hwnd) -> str:
        n = self._user32.GetWindowTextLengthW(hwnd)
        buf = self._ctypes.create_unicode_buffer(n + 1)
        self._user32.GetWindowTextW(hwnd, buf, n + 1)
        return buf.value

    def _find_hwnd_containing(self, part: str):
        """見えている画面のうち、名前に part を含むもの。"""
        found = []
        proto = self._ctypes.WINFUNCTYPE(self._ctypes.c_bool, self._ctypes.wintypes.HWND, self._ctypes.wintypes.LPARAM)

        def cb(hwnd, _):
            if self._user32.IsWindowVisible(hwnd) and part in self._title_of(hwnd):
                found.append(hwnd)
                return False
            return True
        self._user32.EnumWindows(proto(cb), 0)
        return found[0] if found else None

    def _find_hwnd_by_title(self, titles: list[str]):
        """見えている画面のうち、名前(「 - \\リモート」を除く)がちょうど titles のどれかのもの。"""
        found = []
        proto = self._ctypes.WINFUNCTYPE(self._ctypes.c_bool, self._ctypes.wintypes.HWND, self._ctypes.wintypes.LPARAM)

        def cb(hwnd, _):
            if self._user32.IsWindowVisible(hwnd) and strip_remote(self._title_of(hwnd)).strip() in titles:
                found.append(hwnd)
                return False
            return True
        self._user32.EnumWindows(proto(cb), 0)
        return found[0] if found else None

    def _activate(self, hwnd):
        try:
            self._user32.keybd_event(0x12, 0, 0, 0)
            self._user32.keybd_event(0x12, 0, 2, 0)
            self._user32.SetForegroundWindow(hwnd)
        except Exception:
            pass
        time.sleep(0.5)

    def keys(self, keys: str):
        self.check_abort()
        self._log(f"キー {keys}")
        self._keyboard.send_keys(keys, pause=self.key_pause)
        time.sleep(self.step_pause)

    def type(self, text: str):
        self.check_abort()
        self._log(f"文字 {len(text)}文字")
        if not text.isascii():
            # 漢字などはキーで送ると Citrix で文字化けするので、クリップボードから貼り付ける
            self._set_clipboard(text)
            time.sleep(0.3)
            self._keyboard.send_keys("^v", pause=self.key_pause)
            time.sleep(max(self.step_pause, 0.5))
            return
        self._keyboard.send_keys(escape_keys(text), with_spaces=True, pause=self.key_pause)
        time.sleep(self.step_pause)

    def _set_clipboard(self, text: str):
        import win32clipboard   # pywin32(pywinauto といっしょに入る)
        for _ in range(5):
            try:
                win32clipboard.OpenClipboard()
                break
            except Exception:
                time.sleep(0.2)
        try:
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardData(win32clipboard.CF_UNICODETEXT, text)
        finally:
            win32clipboard.CloseClipboard()

    def note(self, msg: str):
        self._log(msg)

    def copy_value(self) -> str | None:
        """いまの欄の値を Ctrl+C で写し、手元のクリップボードから読む(Citrix がクリップボードを渡してくれる)。
        読めなければ None。"""
        self.check_abort()
        import win32clipboard
        mark = "<jrd-copy-mark>"
        self._set_clipboard(mark)
        time.sleep(0.2)
        self._log("キー ^c(値を読む)")
        self._keyboard.send_keys("^c", pause=self.key_pause)
        end = time.time() + 3
        while time.time() < end:
            time.sleep(0.2)
            try:
                win32clipboard.OpenClipboard()
                try:
                    text = win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT)
                except Exception:
                    text = None
                finally:
                    win32clipboard.CloseClipboard()
            except Exception:
                continue
            if text is not None and text != mark:
                return text.strip()
        return None

    def stop(self, msg: str):
        self._log("止めた(設定の stop)")
        raise Abort(msg)

    def wait(self, sec: float):
        end = time.time() + sec
        while time.time() < end:
            time.sleep(min(0.2, end - time.time()))
            self.check_abort()

    def expect_title(self, part: str):
        title = self._foreground_title()
        if part not in title:
            raise Abort(f"想定した画面ではない: '{title}'('{part}' を含むはず)")

    def wait_title(self, part: str, timeout: float = 10, exact: bool = False):
        """前面の画面の名前が part になるまで待つ(Citrixは表示が遅れることがあるため)。
        exact: 名前がちょうど part のときだけ(本体「… for Cube」と確認メッセージを見分ける)。"""
        end = time.time() + timeout
        parts = part if isinstance(part, list) else [part]   # 並べたときは、どれかがちょうど出るまで
        exact = exact or isinstance(part, list)
        next_look = time.time() + 1.0
        while time.time() < end:
            t = self._foreground_title().strip()
            if any((t == p) if exact else (p in t) for p in parts):
                time.sleep(0.3)
                return
            if exact and time.time() > next_look:
                # Citrix ではメッセージが前に出ず、後ろで灰色のまま待っていることがある。見つけたら前に出す
                next_look = time.time() + 1.0
                h = self._find_hwnd_by_title(parts)
                if h:
                    self._log(f"後ろにある「{strip_remote(self._title_of(h))}」を前に出す")
                    self._activate(h)
                    continue
            time.sleep(0.2)
            if self.stop_file.exists():
                raise Abort("STOP ファイルがあるため停止")
        self._log(f"止めた(「{part}」が出ない)")
        raise Abort(f"「{'」か「'.join(parts)}」の画面が出ません(いまの画面: '{self._foreground_title()}')")

    def app_title(self) -> str:
        """達人の本体の画面(名前に「for Cube」)の名前。開いているデータの個人コード・年分が入っている。"""
        h = self._find_hwnd_containing("for Cube")
        return self._title_of(h) if h else ""

    def front_app(self, part: str = "for Cube"):
        """達人の本体の画面(名前に「所得税の達人」と part が入っている)を前に出す。
        ファイルメニューは本体にあるので、業務メニューが前にあると Alt+F が効かない。"""
        self.check_abort()
        h = None
        proto = self._ctypes.WINFUNCTYPE(self._ctypes.c_bool, self._ctypes.wintypes.HWND, self._ctypes.wintypes.LPARAM)
        found = []

        def cb(hwnd, _):
            t = self._title_of(hwnd)
            if self._user32.IsWindowVisible(hwnd) and "所得税の達人" in t and part in t:
                found.append(hwnd)
                return False
            return True
        self._user32.EnumWindows(proto(cb), 0)
        h = found[0] if found else None
        if not h:
            raise Abort("達人の本体の画面が見つかりません")
        for i in range(4):
            if self._user32.GetForegroundWindow() == h:
                self._log("本体を前に出した")
                time.sleep(0.5)
                return
            self._activate(h)
            if i >= 1 and self._user32.GetForegroundWindow() != h:
                from pywinauto import mouse   # 前に出せないときは本体の上の帯をクリック
                rect = self._ctypes.wintypes.RECT()
                self._user32.GetWindowRect(h, self._ctypes.byref(rect))
                mouse.click(coords=((rect.left + rect.right) // 2, rect.top + 12))
                time.sleep(0.8)
        raise Abort(f"達人の本体を前に出せません(いまの画面: '{self._raw_title()}')")

    def paste(self, text: str):
        """クリップボードから貼り付ける(数字も。日本語入力がオンでも全角にならない)。"""
        self.check_abort()
        self._log(f"貼り付け {len(text)}文字")
        self._set_clipboard(text)
        time.sleep(0.3)
        self._keyboard.send_keys("^v", pause=self.key_pause)
        time.sleep(max(self.step_pause, 0.4))

    def row_empty(self):
        """表の今いる行(水色)が空か。画面のキャプチャで見る(欄は Ctrl+C でコピーできないため)。"""
        from .screen import cursor_row_empty
        time.sleep(0.8)
        img = capture_front()
        empty, n = cursor_row_empty(img)
        self._log(f"今いる行: {'見つからない' if empty is None else '空' if empty else '使っている'}(字の点 {n})")
        if empty is None:
            try:
                img.save(Path(self.stop_file).parent / "row_not_found.png")
            except Exception:
                pass
        return empty

    def is_shown(self, title: str) -> bool:
        """その名前(ちょうど)の画面が、前でも後ろでも見えているか。"""
        time.sleep(0.5)
        return self._foreground_title().strip() == title or bool(self._find_hwnd_by_title([title]))

    def wait_stable(self, title: str, seconds: float = 3, timeout: float = 120, blockers=()):
        """前面がちょうど title の画面で、その上に何も出ていない(blockers の名前の画面がどこにも見えていない)
        状態が seconds 秒続くまで待つ。印刷が終わって、印刷中の画面やメッセージが全部消えたのを確かめるため。"""
        end = time.time() + timeout
        since, next_act, tries = None, 0.0, 0
        self._log(f"「{title}」の上に何もない状態を待つ")
        while time.time() < end:
            if self.stop_file.exists():
                raise Abort("STOP ファイルがあるため停止")
            ok = self._foreground_title().strip() == title and not (blockers and self._find_hwnd_by_title(list(blockers)))
            if ok:
                since = since or time.time()
                if time.time() - since >= seconds:
                    return
            else:
                since = None
                if self._foreground_title().strip() != title and not (blockers and self._find_hwnd_by_title(list(blockers))):
                    # 印刷画面が後ろにある(達人の本体や手元の画面が前にある)ときは、印刷画面を前に戻す。
                    # メッセージ(blockers)が出ているあいだは戻さずに待つ
                    h = self._find_hwnd_by_title([title]) if time.time() > next_act else None
                    if h:
                        next_act = time.time() + 2.0
                        tries += 1
                        self._log(f"後ろにある「{title}」を前に出す({tries}回目)")
                        self._activate(h)
                        if tries >= 2 and self._user32.GetForegroundWindow() != h:
                            # 前に出せないときは、その画面の上の帯を直接クリックする(ボタンのない真ん中)
                            from pywinauto import mouse
                            rect = self._ctypes.wintypes.RECT()
                            self._user32.GetWindowRect(h, self._ctypes.byref(rect))
                            mouse.click(coords=((rect.left + rect.right) // 2, rect.top + 12))
                            time.sleep(0.5)
            time.sleep(0.3)
        raise Abort(f"「{title}」の画面に戻りません(いまの画面: '{self._foreground_title()}')。印刷が終わったか見てください")

    def title_is(self, title: str) -> bool:
        """前面の画面の名前がちょうど title か(本体の「… for Cube」と確認メッセージを見分けるため完全一致)。"""
        time.sleep(0.5)
        return self._foreground_title().strip() == title

    def read_control(self, spec: dict | None, pid: str = "") -> str | None:
        if not spec:
            return None
        win = self._desktop.window(title_re=self.app_re.pattern)
        return win.child_window(**spec).window_text()

    def _find_window(self):
        wins = [w for w in self._desktop.windows() if self.app_re.match(strip_remote(w.window_text()))]
        return wins[0] if wins else None

    def _bring_front(self, win):
        try:
            if win.is_minimized():
                win.restore()
            win.set_focus()
        except Exception:
            pass
        time.sleep(0.5)

    def ensure_app(self, launch: dict) -> bool:
        """達人がもう開いていれば前面に出す。開いていなければ起動して、画面が出るまで待つ。
        開いたとき True(このあと after_launch の操作をする)。"""
        win = self._find_window()
        if win is not None:
            self._bring_front(win)
            self.wait_front()
            return False
        target = launch.get("exe") or find_shortcut(launch.get("shortcut_name", "所得税の達人"))
        if target:
            import os
            os.startfile(target)
            timeout = float(launch.get("start_timeout", 120))
        else:
            # Citrix(達人Cube)のように手元から起動できないときは、人が開くのを待つ
            timeout = float(launch.get("wait_for_user", 600))
            print(launch.get("message", "所得税の達人を開いてください。開いたら自動で始めます。"), flush=True)
        end = time.time() + timeout
        while time.time() < end:
            if self.stop_file.exists():
                raise Abort("STOP ファイルがあるため停止")
            time.sleep(1)
            win = self._find_window()
            if win is not None:
                self._bring_front(win)
                self.wait_front()
                return True
        raise Abort(f"所得税の達人の画面が {int(timeout)} 秒たっても出ません")

    def wait_front(self, timeout: float = 600, settle: float = 2.0):
        """達人の画面が一番前に来るまで待つ(Citrix の画面はプログラムから前に出せないことがあるため)。"""
        if self._front_ok():
            return
        for _ in range(2):   # まず自動で前に出してみる
            self._bring_back()
            time.sleep(1.0)
            if self._front_ok():
                time.sleep(settle)
                return
        print("達人の画面の上の青い帯(タイトルのところ)をクリックして、一番前に出してください。前に来たら始めます(続きから)。",
              flush=True)
        end = time.time() + timeout
        while time.time() < end:
            if self.stop_file.exists():
                raise Abort("STOP ファイルがあるため停止")
            time.sleep(0.5)
            if self._front_ok():
                time.sleep(settle)
                return
        raise Abort("達人の画面が一番前に来ないので止めました")

    def click(self, x: int, y: int, size=None):
        """前面の画面(達人の画面)の左上から (x, y) の位置をクリックする(マイナスなら右下から)。
        画面の左上からの位置なので、画面を動かしてもずれない。size([幅, 高さ])と大きさが違えば
        (最大化した・拡大率が違うなど)ずれるので、クリックせずに止める。"""
        self.check_abort()
        from pywinauto import mouse
        rect = self._ctypes.wintypes.RECT()
        self._user32.GetWindowRect(self._user32.GetForegroundWindow(), self._ctypes.byref(rect))
        if size:
            w, h = rect.right - rect.left, rect.bottom - rect.top
            if abs(w - size[0]) > 12 or abs(h - size[1]) > 12:
                raise Abort(f"画面の大きさが想定({size[0]}×{size[1]})と違う({w}×{h})ので、クリックせずに止めました。"
                            "最大化していれば元に戻してください")
        # マイナスは右端・下端からの位置(画面の大きさが変わっても下のボタンを押せるように)
        px = rect.right + int(x) if int(x) < 0 else rect.left + int(x)
        py = rect.bottom + int(y) if int(y) < 0 else rect.top + int(y)
        self._log(f"クリック {x},{y} '{self._raw_title()}'")
        mouse.click(coords=(px, py))
        time.sleep(0.5)

    def click_title(self):
        """前面の画面の上の帯(タイトルバー)の真ん中をクリックする。画面は出ているのにキーが届かない
        (Citrix で入力の向き先が外れている)ときに、その画面にキーが届くようにする。ボタンは押さない。"""
        self.check_abort()
        from pywinauto import mouse
        rect = self._ctypes.wintypes.RECT()
        self._user32.GetWindowRect(self._user32.GetForegroundWindow(), self._ctypes.byref(rect))
        self._log(f"タイトルをクリック '{self._raw_title()}'")
        mouse.click(coords=((rect.left + rect.right) // 2, rect.top + 12))
        time.sleep(0.5)

    def split_pdf(self, src: Path, names: list[Path], delete_src: bool = False):
        from .pdftools import split_pages
        try:
            split_pages(src, names)
        except ValueError as e:
            raise Abort(str(e))
        if delete_src:
            src.unlink()

    def rest_pdf(self, src: Path, skip: int, dst: Path, delete_src: bool = False):
        from .pdftools import rest_pages
        if dst.exists():
            dst.unlink()
        rest_pages(src, skip, dst)
        if delete_src:
            src.unlink()

    def save_pdf(self, path: Path, dialog_title: str = "名前を付けて保存", timeout: float = 300):
        """Microsoft Print to PDF の保存画面(手元のPCに出る)に、保存先を入れて保存し、ファイルができるまで待つ。
        保存画面は前に出ていないこともあるので、画面を探して前に出し、ファイル名の欄に直接入れる。
        最初に開くフォルダは前回ほかで印刷した場所になるので、フォルダごとの完全なパスを入れる。"""
        path.parent.mkdir(parents=True, exist_ok=True)
        if path.exists():
            path.unlink()                     # 作り直し(上書きの確認画面を出さない)
        self._log(f"PDF保存画面を待つ({path.name})")
        end = time.time() + timeout
        dlg = None
        from pywinauto import Desktop
        hwnd, seen_log = None, 0.0
        while hwnd is None:
            # 保存画面が見えるまで、何もしない(早すぎると別の画面にキーが行く)
            if self.stop_file.exists():
                raise Abort("STOP ファイルがあるため停止")
            if time.time() > end:
                raise Abort(f"PDFの保存画面(「{dialog_title}」)が出ません(いまの画面: '{self._raw_title()}')")
            hwnd = self._find_hwnd_containing(dialog_title)
            if hwnd is None:
                if time.time() > seen_log:
                    seen_log = time.time() + 10
                    self._log(f"PDF保存画面がまだ見えない(いまの画面: '{self._raw_title()}')")
                time.sleep(0.5)
        title = self._title_of(hwnd)
        remote = strip_remote(title) != title      # Citrix 側に出た保存画面か
        self._log(f"PDF保存画面が出た: '{title}'")
        time.sleep(1.5)                       # 出た直後は中身の準備ができていないことがあるので待つ
        for _ in range(10):                   # 保存画面を前に出す(前に出たのを確かめるまで)
            if self._user32.GetForegroundWindow() == hwnd:
                break
            self._activate(hwnd)
        else:
            raise Abort(f"PDFの保存画面を前に出せません(いまの画面: '{self._raw_title()}')")
        time.sleep(0.5)
        name = client_path(path) if remote else str(path)
        done = False
        if not remote:
            try:   # ファイル名の欄(auto_id 1001)に直接入れて、入ったのを確かめてから保存ボタン(auto_id 1)を押す
                dlg = Desktop(backend="uia").window(handle=hwnd)
                edit = dlg.child_window(auto_id="1001", control_type="Edit")
                edit.set_edit_text(name)
                time.sleep(0.5)
                if edit.window_text() != name:
                    raise RuntimeError("ファイル名が入っていない")
                dlg.child_window(auto_id="1", control_type="Button").click()
                done = True
                self._log("PDF: ファイル名の欄に入れて保存を押した")
            except Exception as e:
                self._log(f"PDF: 欄に直接入れられない({type(e).__name__})のでキーで入れる")
        if not done:   # Alt+N でファイル名の欄へ → 全部選んで貼り付け → Enter(保存画面が前にあるときだけ)
            if self._user32.GetForegroundWindow() != hwnd:
                self._activate(hwnd)
            if self._user32.GetForegroundWindow() != hwnd:
                raise Abort(f"PDFの保存画面が前にないので止めました(いまの画面: '{self._raw_title()}')")
            self._keyboard.send_keys("%n", pause=self.key_pause)
            time.sleep(0.5)
            self._keyboard.send_keys("^a", pause=self.key_pause)
            time.sleep(0.2)
            self._set_clipboard(name)
            time.sleep(0.3)
            self._keyboard.send_keys("^v", pause=self.key_pause)
            time.sleep(1.0)
            self._keyboard.send_keys("{ENTER}", pause=self.key_pause)
            self._log("PDF: キーでファイル名を入れて Enter")
        last = -1
        while time.time() < end:              # ファイルができて、大きさが止まるまで
            time.sleep(1)
            if path.exists() and path.stat().st_size == last and last > 0:
                self._log(f"PDFができた: {path.name}")
                time.sleep(1.0)
                # 前に戻すのは次の手順(印刷画面を待つ wait_stable)でやる。ここで本体を前に出すと印刷画面が後ろに隠れる
                return
            last = path.stat().st_size if path.exists() else -1
        raise Abort(f"PDFができません: {path}")

    def screenshot(self, path: Path):
        try:
            from PIL import ImageGrab
            ImageGrab.grab().save(path)
        except Exception:
            pass


def find_shortcut(name: str) -> str | None:  # pragma: no cover - Windows 上でのみ意味がある
    """スタートメニュー・デスクトップから、名前に name を含むショートカットを探す。"""
    import os
    roots = []
    for env, sub in [("ProgramData", r"Microsoft\Windows\Start Menu\Programs"),
                     ("APPDATA", r"Microsoft\Windows\Start Menu\Programs"),
                     ("PUBLIC", "Desktop"), ("USERPROFILE", "Desktop"), ("OneDrive", "Desktop"),
                     ("OneDrive", "デスクトップ")]:
        if os.environ.get(env):
            roots.append(Path(os.environ[env]) / sub)
    hits = []
    for root in roots:
        if root.exists():
            hits += [p for p in root.rglob("*.lnk") if name in p.stem]
    hits.sort(key=lambda p: (len(p.stem), str(p)))   # 「所得税の達人」そのものを優先
    return str(hits[0]) if hits else None


def dpi_aware():  # pragma: no cover - Windows 上でのみ意味がある
    """画面の拡大率(125%など)があっても、位置の測り方とクリックの位置をそろえる。"""
    import ctypes
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass
