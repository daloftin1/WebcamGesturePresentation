"""OpenCV presenter dashboard; the camera image stays unobstructed."""
import cv2
import numpy as np

BACKGROUND = (27, 22, 18)
PANEL = (43, 35, 28)
TEXT = (245, 240, 230)
MUTED = (181, 166, 147)
GREEN = (158, 218, 101)
AMBER = (104, 195, 255)


def text(canvas, value, x, y, size=0.5, color=TEXT, thickness=1):
    cv2.putText(canvas, value, (x, y), cv2.FONT_HERSHEY_SIMPLEX,
                size, color, thickness, cv2.LINE_AA)


def fitted_lines(value, width, size=0.48):
    """Wrap messages by rendered width rather than silently cutting them off."""
    lines, line = [], ''
    for word in value.split():
        candidate = f'{line} {word}'.strip()
        if line and cv2.getTextSize(candidate, 0, size, 1)[0][0] > width:
            lines.append(line)
            line = word
        else:
            line = candidate
    return lines + ([line] if line else [])


def buttons(width):
    return {'toggle': (width-324, 18, width-224, 60),
            'focus': (width-212, 18, width-92, 60),
            'exit': (width-80, 18, width-12, 60)}


def hit_button(width, x, y):
    for action, (left, top, right, bottom) in buttons(width).items():
        if left <= x <= right and top <= y <= bottom:
            return action
    return None


def dashboard(frame, *, active, has_focus, countdown, hand_present,
              ready, cooldown, cooldown_total, mode, target, camera,
              message, last_action, action_age, passive=False):
    h, w = frame.shape[:2]
    canvas = np.full((h+300, w, 3), BACKGROUND, dtype=np.uint8)
    canvas[80:80+h] = frame
    text(canvas, 'GESTURE PRESENTER', 16, 31, 0.65, TEXT, 2)
    mode_name = {'dry-run': 'Practice - no slide commands',
                 'keyboard': 'Presentation - arrow keys', 'powerpoint': 'Desktop PowerPoint'}[mode]
    text(canvas, mode_name, 16, 55, 0.43, MUTED)
    for action, box in buttons(w).items():
        x1,y1,x2,y2 = box
        cv2.rectangle(canvas, (x1,y1), (x2,y2), GREEN if action == 'toggle' else PANEL, -1)
        label = ('Pause' if active else 'Start') if action == 'toggle' else 'Focus slides' if action == 'focus' else 'Exit'
        text(canvas, label, x1+10, y1+27, 0.46 if action == 'focus' else 0.58,
             BACKGROUND if action == 'toggle' else TEXT, 2)

    accent = GREEN
    if not active:
        state, hint = 'PAUSED', 'Click Start when you are ready.'
        accent = MUTED
    elif not has_focus:
        state, hint = 'SLIDESHOW NOT FOCUSED', 'Select the deck tab, then click Focus slides if needed.'
        accent = AMBER
    elif countdown > 0:
        state, hint = f'STARTING IN {int(countdown)+1}', 'Get comfortable, then hold your hand still.'
        accent = AMBER
    elif not hand_present:
        state, hint = 'SHOW YOUR HAND', 'Keep one hand visible inside the camera view.'
        accent = AMBER
    elif cooldown > 0:
        state, hint = 'SWIPE RECEIVED', f'Wait {cooldown:.1f}s, then hold still before your next swipe.'
    elif not ready:
        state, hint = 'HOLD STILL', 'Hold your hand steady briefly to prepare a swipe.'
        accent = AMBER
    else:
        state, hint = 'READY TO SWIPE', 'Move right for next. Move left for previous.'

    y = h+80
    cv2.rectangle(canvas, (0,y), (w,y+4), accent, -1)
    text(canvas, state, 16, y+32, 0.66, accent, 2)
    text(canvas, hint, 16, y+58, 0.47)
    text(canvas, 'Hand detected' if hand_present else 'No hand detected', 16, y+82, 0.43, MUTED)
    if cooldown > 0:
        fraction = min(1, max(0, 1-cooldown/cooldown_total))
        cv2.rectangle(canvas, (w-160,y+72), (w-16,y+80), PANEL, -1)
        cv2.rectangle(canvas, (w-160,y+72), (w-160+int(144*fraction),y+80), GREEN, -1)

    recent = last_action and action_age < 2
    detail = last_action if recent else message
    for i, line in enumerate(fitted_lines(detail, w-32)[:2]):
        text(canvas, line, 16, y+111+i*21, 0.48, GREEN if recent else TEXT)
    target_label = target or ('Practice only' if mode == 'dry-run' else 'Focused slideshow' if mode == 'keyboard' else 'One running slideshow')
    for i, line in enumerate(fitted_lines('Target: '+target_label, w-32, 0.41)[:2]):
        text(canvas, line, 16, y+157+i*18, 0.41, MUTED)
    text(canvas, f'Camera {camera}  |  Mirrored view', 16, y+195, 0.4, MUTED)
    text(canvas, 'Preview stays unfocused. Use Start / Pause / Exit buttons.' if passive
         else 'Preview shortcuts: Space start/pause  |  Q / Esc exit', 16, y+214, 0.4, MUTED)
    return canvas
