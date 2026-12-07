"""Monitor-independent Windows target binding and local diagnostics."""
from dataclasses import asdict, dataclass
import logging

log = logging.getLogger('presenter.focus')


@dataclass(frozen=True)
class Window:
    hwnd: int
    title: str
    pid: int
    rect: tuple


class WindowsDesktop:
    def window(self, hwnd):
        import win32gui
        import win32process
        if not hwnd or not win32gui.IsWindow(hwnd):
            return None
        try:
            return Window(hwnd, win32gui.GetWindowText(hwnd),
                          win32process.GetWindowThreadProcessId(hwnd)[1],
                          win32gui.GetWindowRect(hwnd))
        except Exception:
            return None  # A browser window can close between Win32 queries.

    def foreground(self):
        import win32gui
        return self.window(win32gui.GetForegroundWindow())

    def windows(self):
        import win32gui
        result = []
        def collect(hwnd, _):
            if win32gui.IsWindowVisible(hwnd) and not win32gui.IsIconic(hwnd):
                window = self.window(hwnd)
                if window and window.title:
                    result.append(window)
        win32gui.EnumWindows(collect, None)
        return result

    def activate(self, hwnd):
        import win32gui
        win32gui.SetForegroundWindow(hwnd)


class WindowTarget:
    def __init__(self, title, desktop=None, preferred_handle=None):
        self.title = title
        self.desktop = desktop or WindowsDesktop()
        self.preferred_handle = preferred_handle
        self.bound = None
        self.last_diagnostic = None
        self.reason = 'No target selected'
        self.foreground_title = ''

    def matches(self, window):
        return bool(window and self.title.casefold() in window.title.casefold())

    def bind(self):
        matches = [w for w in self.desktop.windows() if self.matches(w)]
        if self.preferred_handle:
            chosen = [w for w in matches if w.hwnd == self.preferred_handle]
            if chosen:
                matches = chosen
        if len(matches) != 1:
            raise RuntimeError(f'Expected one window containing "{self.title}"; found {len(matches)}. Select the slideshow window again.')
        self.bound = matches[0]
        log.info('BOUND expected_title=%r target=%s', self.title, asdict(self.bound))
        self.check()

    def check(self):
        fg = self.desktop.foreground()
        target = self.desktop.window(self.bound.hwnd) if self.bound else None
        self.foreground_title = fg.title if fg else '(no foreground window)'
        # Google Slides can pop out a new slideshow window. Adopt it only when
        # the user puts it in front AND its deck title and process both match.
        if (self.bound and self.matches(fg) and fg.pid == self.bound.pid
                and fg.hwnd != self.bound.hwnd
                and (not self.preferred_handle or not target or not self.matches(target))):
            log.info('REBIND old_hwnd=%s new_hwnd=%s same_pid=%s title=%r',
                     self.bound.hwnd, fg.hwnd, fg.pid, fg.title)
            self.bound = target = fg
        allowed = bool(self.bound and target and fg
                       and self.matches(target) and self.matches(fg)
                       and fg.hwnd == self.bound.hwnd and fg.pid == self.bound.pid)
        self.reason = ('Slideshow focused' if allowed else
                       'Target window closed; reopen the deck and select Start' if not target else
                       'Selected browser window shows another tab; select the deck tab' if not self.matches(target) else
                       'Click the slideshow or use Focus slides; visible is not the same as focused')
        diagnostic = (fg, target, self.reason)
        if diagnostic != self.last_diagnostic:
            log.info('FOCUS allowed=%s reason=%r foreground=%s expected_title=%r target=%s',
                     allowed, self.reason, asdict(fg) if fg else None,
                     self.title, asdict(target) if target else None)
            self.last_diagnostic = diagnostic
        return allowed

    def activate(self):
        if self.check():
            return
        current = self.desktop.window(self.bound.hwnd) if self.bound else None
        if not self.matches(current):
            # Never bring an unrelated tab forward just because its HWND matches.
            raise RuntimeError(self.reason)
        self.desktop.activate(self.bound.hwnd)
        if not self.check():
            raise RuntimeError('Windows did not transfer focus. Click the slideshow itself.')

    def restore_from_preview(self, preview_hwnd):
        """Recover only from our own HighGUI window taking focus."""
        foreground = self.desktop.foreground()
        if not foreground or foreground.hwnd != preview_hwnd:
            return False
        log.info('PREVIEW_FOCUS_RESTORE preview_hwnd=%s expected_title=%r', preview_hwnd, self.title)
        self.activate()
        return True


def configure_preview(title):
    """Keep mouse clicks and frame refreshes from activating the preview."""
    import win32con
    import win32gui
    hwnd = win32gui.FindWindow(None, title)
    if not hwnd:
        raise RuntimeError('Could not find preview window to configure focus protection')
    style = win32gui.GetWindowLong(hwnd, win32con.GWL_EXSTYLE)
    win32gui.SetWindowLong(hwnd, win32con.GWL_EXSTYLE,
                          style | win32con.WS_EX_NOACTIVATE | win32con.WS_EX_APPWINDOW)
    win32gui.SetWindowPos(hwnd, 0, 0, 0, 0, 0,
        win32con.SWP_NOACTIVATE | win32con.SWP_NOSIZE | win32con.SWP_NOMOVE
        | win32con.SWP_NOZORDER | win32con.SWP_FRAMECHANGED)
    enabled = bool(win32gui.GetWindowLong(hwnd, win32con.GWL_EXSTYLE) & win32con.WS_EX_NOACTIVATE)
    log.info('PREVIEW hwnd=%s noactivate=%s foreground=%s', hwnd, enabled,
             asdict(WindowsDesktop().foreground()) if WindowsDesktop().foreground() else None)
    if not enabled:
        raise RuntimeError('Could not enable preview focus protection')
    return hwnd
