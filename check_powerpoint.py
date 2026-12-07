"""Read-only PowerPoint check; --test-navigation moves one slide and back."""
import argparse
import sys
from webcam import SlideController


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--test-navigation', action='store_true')
    args = parser.parse_args()
    controller = SlideController('powerpoint')
    try:
        print(controller.prepare())
        show = controller.show
        start = show.View.Slide.SlideIndex
        print(f'Current slide: {start}; slideshow HWND: {show.HWND}')
        if not args.test_navigation:
            print('Read-only check passed. No navigation sent.')
            return 0
        print(controller.send('right'))
        reverse = 'left'
        if show.View.Slide.SlideIndex == start:
            print(controller.send('left'))
            reverse = 'right'
        if show.View.Slide.SlideIndex == start:
            raise RuntimeError('Need at least two visible slides to test navigation')
        print(controller.send(reverse))
        if show.View.Slide.SlideIndex != start:
            raise RuntimeError('Original slide not restored')
        print('PASS: actual PowerPoint slide changed and returned to the original slide.')
        return 0
    except Exception as exc:
        print(f'FAIL: {exc}')
        if exc.__cause__:
            print(f'Underlying COM error: {exc.__cause__}')
        print('Open desktop PowerPoint and start one regular slideshow with at least two visible slides.')
        print('If already open, run both applications as the same Windows user without administrator elevation.')
        return 1


if __name__ == '__main__':
    sys.exit(main())
