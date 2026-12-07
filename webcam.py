"""Cross-platform webcam swipe presentation controller."""
import argparse
import logging
from logging.handlers import RotatingFileHandler
from collections import deque
from pathlib import Path
import platform
import time


class SwipeDetector:
    def __init__(self, threshold=0.22, cooldown=1.5):
        self.threshold, self.cooldown = threshold, cooldown
        self.points = deque()
        self.last_swipe = float('-inf')
        self.ready = False

    def reset(self):
        self.points.clear()
        self.ready = False

    def update(self, now, x, y):
        self.points.append((now, x, y))
        while self.points and now - self.points[0][0] > 0.65:
            self.points.popleft()
        recent = [p for p in self.points if now - p[0] <= 0.25]
        if (len(recent) >= 4 and recent[-1][0] - recent[0][0] >= 0.18
                and max(p[1] for p in recent) - min(p[1] for p in recent) < 0.045
                and max(p[2] for p in recent) - min(p[2] for p in recent) < 0.06):
            self.ready = True
        if len(self.points) < 4 or not self.ready or now - self.last_swipe < self.cooldown:
            return None
        first = self.points[0]
        dx, dy = x - first[1], y - first[2]
        travel = sum(abs(b[1] - a[1]) for a, b in zip(self.points, list(self.points)[1:]))
        if (now-first[0] >= 0.12 and abs(dx) >= self.threshold
                and abs(dy) < 0.12 and abs(dx) > 1.8*abs(dy) and abs(dx) >= 0.75*travel):
            self.last_swipe = now
            self.reset()
            return 'right' if dx > 0 else 'left'
        return None


def open_camera(cv2, index=None, backend='auto', scan=False):
    apis = {'dshow': cv2.CAP_DSHOW, 'msmf': cv2.CAP_MSMF,
            'avfoundation': cv2.CAP_AVFOUNDATION, 'any': cv2.CAP_ANY}
    defaults = ['dshow', 'msmf', 'any'] if platform.system() == 'Windows' else ['avfoundation', 'any'] if platform.system() == 'Darwin' else ['any']
    found = False
    for device in ([index] if index is not None else range(4)):
        for name in (defaults if backend == 'auto' else [backend]):
            print(f'Trying camera {device} / {name}', flush=True)
            cap = cv2.VideoCapture(device, apis[name])
            if cap.isOpened():
                cap.set(cv2.CAP_PROP_FRAME_WIDTH, 640)
                cap.set(cv2.CAP_PROP_FRAME_HEIGHT, 480)
                for _ in range(8):
                    ok, frame = cap.read()
                    if ok and frame is not None and frame.size:
                        print(f'Camera {device} / {name}: frames OK {frame.shape}', flush=True)
                        if not scan:
                            return cap, f'{device} / {name}'
                        found = True
                        break
            cap.release()
    if scan:
        return found, ''
    raise RuntimeError('No camera supplied frames. Close Teams/Zoom/Camera; enable Windows camera and desktop-app permissions; try --camera 1 --backend msmf or --diagnose-cameras.')


class SlideController:
    def __init__(self, mode, window_title=None):
        self.mode = mode
        self.window_title = window_title
        self.keyboard_window = None
        self.show = None
        self.show_handle = None
        self.target = None
        self.preferred_handle = None

    def keyboard_has_focus(self):
        if self.mode != 'keyboard' or not self.window_title:
            return True
        return bool(self.target and self.target.check())

    def focus_slideshow(self):
        """Transfer focus once, following the user's Start action."""
        if self.mode == 'keyboard' and self.window_title:
            if self.target is None:
                raise RuntimeError('Select Start to bind a presentation first')
            self.target.activate()

    @staticmethod
    def get_powerpoint():
        import win32com.client
        try:
            return win32com.client.GetActiveObject('PowerPoint.Application')
        except Exception as exc:
            raise RuntimeError('Cannot attach to desktop PowerPoint. Open it and start Slide Show; run --diagnose-powerpoint') from exc

    def prepare(self):
        """Bind to one existing slideshow before enabling recognition."""
        self.show = None
        self.show_handle = None
        if self.mode == 'keyboard' and self.window_title:
            if platform.system() != 'Windows':
                raise RuntimeError('--window-title focus protection currently requires Windows')
            from window_focus import WindowTarget
            self.target = WindowTarget(self.window_title, preferred_handle=self.preferred_handle)
            self.target.bind()
            self.keyboard_window = self.target.bound.hwnd
            return f'Focus slideshow: {self.window_title}'
        if self.mode == 'keyboard' and platform.system() == 'Windows':
            raise RuntimeError('Select a target using start.bat or provide --window-title')
        if self.mode != 'powerpoint':
            return f'{self.mode} ready'
        app = self.get_powerpoint()
        if app.SlideShowWindows.Count != 1:
            raise RuntimeError('Start exactly one PowerPoint Slide Show (F5)')
        show = app.SlideShowWindows(1)
        if show.Presentation.SlideShowSettings.RangeType == 3:
            raise RuntimeError('Use a regular slideshow, not a named custom show')
        self.show_handle = show.HWND
        self.show = show
        return f'Connected: {show.Presentation.Name}'

    def send_powerpoint(self, direction):
        if self.show is None:
            raise RuntimeError('Start/Pause to connect to a slideshow first')
        app = self.get_powerpoint()
        if app.SlideShowWindows.Count != 1 or app.SlideShowWindows(1).HWND != self.show_handle:
            raise RuntimeError('Slideshow changed or closed. Pause and reconnect')
        show = self.show
        presentation = show.Presentation
        settings = presentation.SlideShowSettings
        if settings.RangeType == 3:
            raise RuntimeError('Named custom shows are not supported')
        first, last = 1, presentation.Slides.Count
        if settings.RangeType == 2:
            first, last = settings.StartingSlide, settings.EndingSlide
        order = [i for i in range(first, last+1)
                 if not presentation.Slides(i).SlideShowTransition.Hidden]
        before = show.View.Slide.SlideIndex
        if before not in order:
            raise RuntimeError('Current slide is outside the configured show range')
        position = order.index(before)
        target_position = position + (1 if direction == 'right' else -1)
        if not 0 <= target_position < len(order):
            return f'Already at {"last" if direction == "right" else "first"} slide ({before})'
        target = order[target_position]
        # An explicit slide target skips animation steps and never exits the show.
        # Never retry a navigation command: a busy/error response pauses recognition.
        show.View.GotoSlide(target)
        after = show.View.Slide.SlideIndex
        if after != target:
            raise RuntimeError(f'Slide change unconfirmed (wanted {target}, got {after}); paused')
        return f'Confirmed slide {before} -> {after}'

    def send(self, direction):
        if direction not in ('right', 'left'):
            raise ValueError('Direction must be right or left')
        if self.mode == 'dry-run':
            return f'TEST {direction}: no command sent'
        if self.mode == 'powerpoint':
            return self.send_powerpoint(direction)
        if self.window_title:
            if not self.keyboard_has_focus():
                raise RuntimeError('Slideshow lost focus. Start again, then focus slideshow')
        import pyautogui
        logging.getLogger('presenter').info('KEY direction=%s target_title=%r hwnd=%s',
            direction, self.window_title, self.target.bound.hwnd if self.target else None)
        pyautogui.press(direction)
        return f'{direction} key sent to focused app'


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--camera', type=int, help='Device index; default tries 0 through 3')
    parser.add_argument('--backend', choices=['auto','dshow','msmf','avfoundation','any'], default='auto')
    parser.add_argument('--diagnose-cameras', action='store_true')
    parser.add_argument('--diagnose-powerpoint', action='store_true', help='Check COM and running slideshow without navigating')
    parser.add_argument('--control', choices=['powerpoint','keyboard','dry-run'], default='keyboard',
                        help='Arrow-key control (default), practice, or optional Windows PowerPoint COM')
    parser.add_argument('--window-title', help='Keyboard mode: bind to one matching Windows window; pause if focus changes')
    parser.add_argument('--window-handle', type=int, help='Explicit Windows target handle (launcher supplies this)')
    parser.add_argument('--diagnose-windows', action='store_true', help='Log foreground, visible windows and monitor bounds without opening camera')
    parser.add_argument('--threshold', type=float, default=0.22)
    parser.add_argument('--cooldown', type=float, default=1.5)
    args = parser.parse_args()
    log_dir = Path(__file__).resolve().parent / 'logs'
    log_dir.mkdir(exist_ok=True)
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(name)s %(message)s',
        handlers=[logging.StreamHandler(), RotatingFileHandler(log_dir/'presenter.log',
            maxBytes=1_000_000, backupCount=2, encoding='utf-8')])
    logger = logging.getLogger('presenter')
    logger.info('START control=%s expected_title=%r preferred_hwnd=%s',
                args.control, args.window_title, args.window_handle)
    if args.diagnose_windows:
        if platform.system() != 'Windows':
            parser.error('--diagnose-windows requires Windows')
        import win32api
        from dataclasses import asdict
        from window_focus import WindowsDesktop
        desktop = WindowsDesktop()
        logger.info('FOREGROUND %s', desktop.foreground())
        logger.info('EXPECTED title=%r handle=%s', args.window_title, args.window_handle)
        for monitor, _, rect in win32api.EnumDisplayMonitors():
            logger.info('MONITOR rect=%s info=%s', rect, win32api.GetMonitorInfo(monitor))
        for window in desktop.windows():
            logger.info('WINDOW %s', asdict(window))
        return 0
    if not 0.08 <= args.threshold <= 0.8 or args.cooldown < 0.5:
        parser.error('threshold must be 0.08..0.8 and cooldown >= 0.5 seconds')
    if args.diagnose_powerpoint:
        if platform.system() != 'Windows':
            raise RuntimeError('Direct PowerPoint control requires Windows; use keyboard mode on macOS')
        controller = SlideController('powerpoint')
        print(controller.prepare())
        print(f'Current slide: {controller.show.View.Slide.SlideIndex}; no navigation sent')
        return 0
    import cv2
    if args.diagnose_cameras:
        found, _ = open_camera(cv2, args.camera, args.backend, True)
        return 0 if found else 1
    import mediapipe as mp
    from preview_ui import dashboard, hit_button
    model = Path(__file__).resolve().with_name('hand_landmarker.task')
    options = mp.tasks.vision.HandLandmarkerOptions(
        base_options=mp.tasks.BaseOptions(model_asset_path=str(model)),
        running_mode=mp.tasks.vision.RunningMode.VIDEO, num_hands=1,
        min_hand_detection_confidence=0.6, min_tracking_confidence=0.6)
    cap, camera_status = open_camera(cv2, args.camera, args.backend)
    detector = SwipeDetector(args.threshold, args.cooldown)
    controller = SlideController(args.control, args.window_title)
    controller.preferred_handle = args.window_handle
    active, arm_at, quitting = False, float('inf'), False
    status = 'Right swipe: next slide. Left swipe: previous slide.'
    last_action, last_action_at = '', float('-inf')
    preview_width = 640
    title = 'Webcam Gesture Presentation'

    def toggle():
        nonlocal active, arm_at, status, last_action
        if not active:
            try:
                connection = controller.prepare()
                controller.focus_slideshow()
            except Exception as exc:
                status = str(exc).splitlines()[0]
                print(status, flush=True)
                detector.reset()
                return
        active = not active
        arm_at = time.monotonic()+3 if active else float('inf')
        detector.reset()
        last_action = ''
        status = (('Practice safely: no slide commands will be sent.' if args.control == 'dry-run'
                   else 'Connected. Start brings your slideshow into focus.' if args.window_title
                   else connection) if active else 'Paused. Slide commands are disabled.')

    def click(event, x, y, flags, data):
        nonlocal quitting, arm_at, status
        if event == cv2.EVENT_LBUTTONDOWN:
            action = hit_button(preview_width, x, y)
            if action == 'toggle':
                toggle()
            elif action == 'exit':
                quitting = True
            elif action == 'focus' and active and controller.target:
                try:
                    controller.focus_slideshow()
                    detector.reset()
                    arm_at = time.monotonic()+3
                except Exception as exc:
                    status = str(exc)
                    logger.warning('FOCUS_REQUEST failed=%s', exc)

    connections = [(0,1),(1,2),(2,3),(3,4),(0,5),(5,6),(6,7),(7,8),(5,9),(9,10),(10,11),(11,12),(9,13),(13,14),(14,15),(15,16),(13,17),(0,17),(17,18),(18,19),(19,20)]
    timestamp = 0
    preview_hwnd = None
    next_preview_restore = 0
    try:
        passive_preview = platform.system() == 'Windows' and args.control == 'keyboard' and bool(args.window_title)
        initial_foreground = None
        if passive_preview:
            from window_focus import WindowsDesktop, configure_preview
            desktop = WindowsDesktop()
            initial_foreground = desktop.foreground()
        cv2.namedWindow(title)
        if passive_preview:
            preview_hwnd = configure_preview(title)
            # HighGUI creation can activate a window once. Restore the previous
            # foreground only if the new preview was responsible for the change.
            if initial_foreground and desktop.foreground() and desktop.foreground().hwnd == preview_hwnd:
                try:
                    desktop.activate(initial_foreground.hwnd)
                except Exception as exc:
                    logger.warning('Preview creation focus restore failed: %s', exc)
        cv2.setMouseCallback(title, click)
        with mp.tasks.vision.HandLandmarker.create_from_options(options) as tracker:
            while not quitting:
                ok, frame = cap.read()
                if not ok or frame is None:
                    raise RuntimeError('Camera stopped delivering frames. Reconnect and restart.')
                frame = cv2.flip(frame, 1)
                now = time.monotonic()
                if active and preview_hwnd and controller.target and now >= next_preview_restore:
                    try:
                        if controller.target.restore_from_preview(preview_hwnd):
                            detector.reset()
                            arm_at = max(arm_at, now+0.5)
                    except Exception as exc:
                        logger.warning('PREVIEW_FOCUS_RESTORE blocked=%s', exc)
                    next_preview_restore = now+0.5
                has_focus = controller.keyboard_has_focus() if active else True
                if active and not has_focus:
                    detector.reset()
                timestamp = max(timestamp+1, int(now*1000))
                result = tracker.detect_for_video(mp.Image(image_format=mp.ImageFormat.SRGB, data=cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)), timestamp)
                h, w = frame.shape[:2]
                preview_width = w
                if result.hand_landmarks:
                    hand = result.hand_landmarks[0]
                    pts = [(int(p.x*w), int(p.y*h)) for p in hand]
                    for a,b in connections:
                        cv2.line(frame, pts[a], pts[b], (0,255,0), 2)
                    for p in pts:
                        cv2.circle(frame, p, 3, (0,255,255), -1)
                    if active and has_focus and now >= arm_at:
                        x = sum(hand[i].x for i in (0,5,9,13,17))/5
                        y = sum(hand[i].y for i in (0,5,9,13,17))/5
                        direction = detector.update(now,x,y)
                        if direction:
                            try:
                                last_action = ('NEXT: ' if direction == 'right' else 'PREVIOUS: ') + controller.send(direction)
                                last_action_at = now
                            except Exception as exc:
                                status = 'Control failed: '+str(exc).splitlines()[0]
                                active = False
                                detector.reset()
                            print(last_action if active else status, flush=True)
                else:
                    detector.reset()
                cooldown = max(0, args.cooldown-(now-detector.last_swipe))
                display = dashboard(frame, active=active, has_focus=has_focus,
                    countdown=max(0, arm_at-now) if active else 0,
                    hand_present=bool(result.hand_landmarks), ready=detector.ready,
                    cooldown=cooldown, cooldown_total=args.cooldown, mode=args.control,
                    target=args.window_title, camera=camera_status,
                    message=(f'{controller.target.reason}. Foreground: {controller.target.foreground_title}'
                             if active and not has_focus and controller.target else status),
                    passive=passive_preview,
                    last_action=last_action, action_age=now-last_action_at if active else float('inf'))
                cv2.imshow(title,display)
                key = cv2.waitKey(1) & 0xff
                if key in (ord('q'),27):
                    break
                if key == ord(' '):
                    toggle()
                if cv2.getWindowProperty(title,cv2.WND_PROP_VISIBLE) < 1:
                    break
    finally:
        cap.release()
        cv2.destroyAllWindows()
    return 0


if __name__ == '__main__':
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        print('Stopped.')
    except Exception as exc:
        print(f'Error: {exc}')
        raise SystemExit(1)
