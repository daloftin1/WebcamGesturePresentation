import unittest
from webcam import SwipeDetector, SlideController

class GestureTests(unittest.TestCase):
    def sample(self, detector, points, start=0):
        return [detector.update(start+i/30,x,y) for i,(x,y) in enumerate(points)]

    def test_directions_and_one_command_per_swipe(self):
        for sign, expected in [(1,'right'),(-1,'left')]:
            d=SwipeDetector()
            points=[(.5,.5)]*10+[(.5+sign*i*.025,.5) for i in range(1,15)]
            events=[e for e in self.sample(d,points) if e]
            self.assertEqual(events,[expected])

    def test_stationary_jitter_and_vertical_are_ignored(self):
        for points in [[(.5+(i%2)*.01,.5) for i in range(90)],
                       [(.5,.5)]*10+[(.5,.5+i*.03) for i in range(15)]]:
            self.assertFalse(any(self.sample(SwipeDetector(),points)))

    def test_loss_requires_rearming(self):
        d=SwipeDetector()
        self.sample(d,[(.5,.5)]*10)
        d.reset()
        self.assertFalse(any(self.sample(d,[(.2+i*.03,.5) for i in range(15)],1)))

    def test_cooldown_blocks_second_swipe(self):
        d=SwipeDetector()
        points=[(.3,.5)]*10+[(.3+i*.025,.5) for i in range(1,12)]
        self.assertEqual([e for e in self.sample(d,points) if e],['right'])
        self.assertFalse(any(self.sample(d,points,.75)))

    def test_dry_run(self):
        self.assertIn('no command',SlideController('dry-run').send('right'))

class PowerPointTests(unittest.TestCase):
    def setup_show(self, hidden=(), first=1, last=4, count=1):
        from types import SimpleNamespace as NS
        from unittest.mock import Mock
        view=NS(Slide=NS(SlideIndex=first))
        def goto(index):
            view.Slide.SlideIndex=index
        view.GotoSlide=Mock(side_effect=goto)
        slides=Mock(side_effect=lambda i:NS(SlideShowTransition=NS(Hidden=i in hidden)))
        slides.Count=4
        presentation=NS(Name='Test presentation',Slides=slides,
                        SlideShowSettings=NS(RangeType=2,StartingSlide=first,EndingSlide=last))
        show=NS(HWND=123,View=view,Presentation=presentation)
        windows=Mock(return_value=show)
        windows.Count=count
        app=NS(SlideShowWindows=windows)
        controller=SlideController('powerpoint')
        controller.get_powerpoint=Mock(return_value=app)
        return controller,show,app

    def test_confirmed_next_and_previous(self):
        c,s,_=self.setup_show()
        c.prepare()
        self.assertIn('1 -> 2',c.send('right'))
        self.assertIn('2 -> 1',c.send('left'))
        self.assertEqual(s.View.GotoSlide.call_count,2)

    def test_boundaries_do_not_exit_or_send_commands(self):
        c,s,_=self.setup_show()
        c.prepare()
        self.assertIn('first',c.send('left'))
        s.View.Slide.SlideIndex=4
        self.assertIn('last',c.send('right'))
        s.View.GotoSlide.assert_not_called()

    def test_hidden_slides_are_skipped(self):
        c,s,_=self.setup_show(hidden=(2,3))
        c.prepare()
        self.assertIn('1 -> 4',c.send('right'))
        self.assertIn('4 -> 1',c.send('left'))

    def test_multiple_or_missing_shows_rejected(self):
        for count in (0,2):
            c,s,_=self.setup_show(count=count)
            with self.assertRaises(RuntimeError): c.prepare()
            s.View.GotoSlide.assert_not_called()

    def test_replaced_show_rejected(self):
        c,s,_=self.setup_show()
        c.prepare()
        s.HWND=456
        with self.assertRaises(RuntimeError): c.send('right')
        s.View.GotoSlide.assert_not_called()

    def test_unconfirmed_command_is_not_retried(self):
        c,s,_=self.setup_show()
        c.prepare()
        s.View.GotoSlide.side_effect=None
        with self.assertRaisesRegex(RuntimeError,'unconfirmed'): c.send('right')
        s.View.GotoSlide.assert_called_once_with(2)

    def test_range_and_invalid_direction(self):
        c,s,_=self.setup_show(first=2,last=3)
        c.prepare()
        self.assertIn('2 -> 3',c.send('right'))
        self.assertIn('last',c.send('right'))
        with self.assertRaises(ValueError): c.send('down')

    def test_custom_show_rejected(self):
        c,s,_=self.setup_show()
        s.Presentation.SlideShowSettings.RangeType=3
        with self.assertRaises(RuntimeError): c.prepare()


class KeyboardFocusTests(unittest.TestCase):
    def setup_target(self, title='HCI Demo - Google Slides'):
        from window_focus import Window, WindowTarget
        class Desktop:
            def __init__(self):
                self.items = {123: Window(123, title, 42, (2560, 0, 4480, 1080))}
                self.fg = 123
                self.activations = []
            def window(self, hwnd): return self.items.get(hwnd)
            def windows(self): return list(self.items.values())
            def foreground(self): return self.window(self.fg)
            def activate(self, hwnd):
                self.activations.append(hwnd)
                self.fg = hwnd
        d = Desktop()
        t = WindowTarget(title, d)
        t.bind()
        c = SlideController('keyboard', title)
        c.target = t
        return c, t, d

    def test_generic_presentations_only_send_arrow_keys(self):
        from unittest.mock import Mock, patch
        for title in ('HCI Demo - Google Slides', 'My presentation - Firefox', 'Slide viewer'):
            c, t, d = self.setup_target(title)
            c.get_powerpoint = Mock(side_effect=AssertionError('No COM in keyboard mode'))
            keys = Mock()
            with patch.dict('sys.modules', {'pyautogui': keys}):
                c.send('right')
                c.send('left')
                self.assertEqual([call.args for call in keys.press.call_args_list], [('right',), ('left',)])
                c.get_powerpoint.assert_not_called()

    def test_start_transfers_focus_once_without_polling_activation(self):
        from window_focus import Window
        c, t, d = self.setup_target()
        d.items[456] = Window(456, 'Another application', 55, (0, 0, 2560, 1440))
        d.fg = 456
        self.assertFalse(c.keyboard_has_focus())
        c.focus_slideshow()
        self.assertTrue(c.keyboard_has_focus())
        for _ in range(10): c.keyboard_has_focus()
        self.assertEqual(d.activations, [123])

    def test_unrelated_windows_and_changed_tabs_block_keys(self):
        from unittest.mock import Mock, patch
        from window_focus import Window
        c, t, d = self.setup_target()
        keys = Mock()
        d.items[456] = Window(456, 'Project assignment - Chrome', 42, (2560, 0, 4480, 1080))
        d.fg = 456
        with patch.dict('sys.modules', {'pyautogui': keys}):
            with self.assertRaises(RuntimeError): c.send('right')
            d.fg = 123
            d.items[123] = Window(123, 'Another browser tab', 42, (2560, 0, 4480, 1080))
            with self.assertRaises(RuntimeError): c.send('left')
            with self.assertRaises(RuntimeError): c.focus_slideshow()
            keys.press.assert_not_called()
            self.assertEqual(d.activations, [])

    def test_duplicate_titles_require_explicit_selection(self):
        from window_focus import Window, WindowTarget
        c, t, d = self.setup_target()
        d.items[456] = Window(456, t.title, 42, (0, 0, 2560, 1440))
        with self.assertRaises(RuntimeError): WindowTarget(t.title, d).bind()
        selected = WindowTarget(t.title, d, preferred_handle=456)
        selected.bind()
        self.assertEqual(selected.bound.hwnd, 456)

    def test_foreground_popout_with_same_deck_and_process_is_rebound(self):
        from window_focus import Window
        c, t, d = self.setup_target()
        d.items[456] = Window(456, t.title, 42, (-1920, 0, 0, 1080))
        d.fg = 456
        self.assertTrue(c.keyboard_has_focus())
        self.assertEqual(t.bound.hwnd, 456)
        self.assertEqual(d.activations, [])

    def test_same_title_in_unrelated_process_is_blocked(self):
        from window_focus import Window
        c, t, d = self.setup_target()
        d.items[456] = Window(456, t.title, 999, (2560, 0, 4480, 1080))
        d.fg = 456
        self.assertFalse(c.keyboard_has_focus())
        self.assertEqual(t.bound.hwnd, 123)

    def test_monitor_coordinates_do_not_gate_recognition(self):
        from window_focus import Window
        c, t, d = self.setup_target()
        for rect in ((2560, 0, 4480, 1080), (-1920, -1080, 0, 0), (0, 0, 2560, 1440)):
            d.items[123] = Window(123, t.title, 42, rect)
            self.assertTrue(c.keyboard_has_focus())

    def test_closed_target_and_reused_handle_are_blocked(self):
        from window_focus import Window
        c, t, d = self.setup_target()
        d.items.clear()
        self.assertFalse(c.keyboard_has_focus())
        d.items[123] = Window(123, t.title, 999, (2560, 0, 4480, 1080))
        self.assertFalse(c.keyboard_has_focus())

    def test_focus_diagnostics_include_foreground_and_expected_target(self):
        from window_focus import Window
        c, t, d = self.setup_target()
        d.items[456] = Window(456, 'Unrelated app', 55, (0, 0, 2560, 1440))
        d.fg = 456
        with self.assertLogs('presenter.focus', level='INFO') as output:
            self.assertFalse(c.keyboard_has_focus())
        message = ' '.join(output.output)
        for expected in ('foreground=', 'expected_title=', 'target=', 'Unrelated app', t.title):
            self.assertIn(expected, message)

    def test_preview_focus_is_restored_but_unrelated_apps_are_left_alone(self):
        from window_focus import Window
        c, t, d = self.setup_target()
        d.items[789] = Window(789, 'Webcam Gesture Presentation', 88, (100,100,740,880))
        d.items[456] = Window(456, 'Another app', 55, (0,0,2560,1440))
        d.fg = 456
        self.assertFalse(t.restore_from_preview(789))
        self.assertEqual(d.activations, [])
        d.fg = 789
        self.assertTrue(t.restore_from_preview(789))
        self.assertEqual(d.fg, 123)
        self.assertEqual(d.activations, [123])


if __name__=='__main__':
    unittest.main()
