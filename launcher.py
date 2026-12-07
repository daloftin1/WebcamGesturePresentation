"""Small startup menu using the same Python environment as the controller."""
from pathlib import Path
import platform
import subprocess
import sys


def choose(prompt, choices):
    while True:
        answer = input(prompt).strip()
        if answer in choices:
            return answer
        print('Choose one of the numbers shown, or 0 to exit.')


def main():
    print('\nGESTURE PRESENTER\n')
    print('1  Practice (no slide commands)')
    print('2  Presentation (Google Slides, browser or another app)')
    print('0  Exit\n')
    choice = choose('Choose a mode: ', {'0', '1', '2'})
    if choice == '0':
        return 0
    args = ['--control', 'dry-run' if choice == '1' else 'keyboard']
    if choice == '2' and platform.system() == 'Windows':
        import win32gui
        titles = []
        handles = {}
        def collect(hwnd, _):
            title = win32gui.GetWindowText(hwnd)
            if (win32gui.IsWindowVisible(hwnd) and title.strip()
                    and title != 'Webcam Gesture Presentation'):
                titles.append(title)
                handles.setdefault(title, []).append(hwnd)
        win32gui.EnumWindows(collect, None)
        titles = sorted(set(titles))
        if titles:
            print('\nChoose the window running your slideshow (not the editor or this menu):')
            for i, title in enumerate(titles, 1):
                print(f'{i}  {title}')
            print('0  Exit')
            picked = choose('Choose your presentation: ', {'0'} | {str(i) for i in range(1, len(titles)+1)})
            if picked == '0':
                return 0
            title = titles[int(picked)-1]
            if len(handles[title]) != 1:
                print('Duplicate window titles: close the duplicate window and try again.')
                return 1
            args += ['--window-handle', str(handles[title][0])]
            for extension in ('.pptx', '.ppt'):
                end = title.casefold().find(extension)
                if end >= 0:
                    title = title[:end+len(extension)]
                    break
            # Chrome adds transient suffixes (e.g. memory usage) to its title.
            for suffix in (' - Google Chrome', ' - Microsoft Edge', ' - Mozilla Firefox'):
                title = title.split(suffix)[0]
        else:
            print('\nOpen your browser slideshow before continuing.')
            title = input('Presentation window title (blank to exit): ').strip()
            if not title:
                return 0
        args += ['--window-title', title]
        print('\nStart your slideshow, then click Start in the preview.')
        print('Start automatically brings the chosen slideshow into focus.')
    else:
        print('\nThe preview starts paused. Click Start when ready.')
        if choice == '2':
            print('Focus your slideshow during the three-second preparation delay.')
    root = Path(__file__).resolve().parent
    return subprocess.call([sys.executable, str(root/'webcam.py'), *args], cwd=root)


if __name__ == '__main__':
    try:
        raise SystemExit(main())
    except (KeyboardInterrupt, EOFError):
        print('\nStopped.')
