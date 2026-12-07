# WebcamGesturePresentation

University HCI prototype: control a presentation with webcam hand swipes. Either hand works. In the mirrored view, swipe right for the next slide and left for the previous slide. Frames are processed locally, never recorded or uploaded.

## Quick start: Google Slides or another presentation app

No desktop PowerPoint, browser extension, account connection, or presentation API integration is required. The controller sends ordinary Right/Left arrow key presses using the existing Python dependencies. Your slideshow must accept those keys.

1. Open your Google Slides deck and enter **Slideshow** mode. If it opens a separate window, use that slideshow window as the target.
2. Double-click **start.bat**. Choose **2 - Presentation**.
3. Select the window running your slideshow from the list. The list includes other open windows, so check its title carefully. Choose the slideshow, not the editor or terminal.
4. The preview starts paused. Click **Start**. On Windows it brings the selected window to the foreground, then gives you three seconds to prepare.
5. Hold one visible hand still briefly until **READY TO SWIPE**. Swipe horizontally across about 22% of the camera width in less than 0.65 seconds. Keep vertical movement small.
6. Right means next; left means previous. Hold still between gestures. A 1.5-second cooldown and a hold-still rearm step limit repeated commands.
7. Click **Pause** in the preview to stop gestures or **Exit** to quit. In guarded Windows presentation mode the preview deliberately stays unfocused, so use its mouse buttons rather than relying on Space/Q/Esc. Practice mode still supports those keyboard shortcuts. Closing the preview or Ctrl+C also quits.

If you switch away from the selected window or to a differently titled browser tab, recognition waits and clears its gesture history. It resumes when the target regains focus. It does not repeatedly steal focus while you work. A focus change at the exact instant of key delivery pauses control safely; click Start again to reconnect.

## Two monitors and focus diagnostics

The slideshow can be on either monitor, including one with negative desktop coordinates. Windows has one foreground window across all monitors: a slideshow being visible on monitor 2 does not mean it receives arrow keys while an editor, assignment tab or another app is active on monitor 1.

Guarded Windows previews use `WS_EX_NOACTIVATE`, so normal preview clicks should not activate them. If HighGUI or automation explicitly activates the preview while recognition is enabled, the controller restores the selected slideshow and resets gesture history. This recovery only applies to its own preview, never to an unrelated foreground app. Click **Focus slides** to explicitly return to the bound slideshow. If its browser window is displaying a different tab, select the deck tab first; the controller refuses to focus or send arrows to the unrelated tab.

The dashboard now says **SLIDESHOW NOT FOCUSED** and displays the actual foreground title when blocked. A new foreground slideshow window may be adopted only if both the selected deck title and the original browser process match. A specifically selected, still-valid handle is kept when duplicate matching windows exist. A new browser process or ambiguous target requires explicit reselection. Monitor positions never decide whether keys are allowed.

Local rotating diagnostics are written to **logs/presenter.log** and the console. They record Start, bindings, foreground/target changes, key delivery, preview-focus recovery, window handles, process IDs, titles and desktop bounds. They are not uploaded and the logs directory is ignored by Git. To inspect window and monitor state without opening the camera or sending keys:

```powershell
.\.venv\Scripts\python.exe webcam.py --diagnose-windows --window-title "My Deck"
```

In an agent sandbox, desktop diagnostics and the live controller must run in the actual user desktop session; a restricted shell can expose a different window inventory. Run the command from your normal terminal for local diagnosis.

Start/pause, countdown, hand detection, readiness, cooldown progress, transient NEXT/PREVIOUS feedback, target and camera status are shown on the dashboard. The camera view remains unobstructed. Practice mode sends no commands.

Keyboard mode confirms key delivery, not the slide number. It follows the presentation app's animation and end-of-show behavior. The title guard cannot distinguish an editor from a slideshow in the same browser tab: stay in slideshow mode while active, and pause before exiting it. A separate slideshow window makes the target easier to identify.

## Installation

Use Python 3.11 (64 bit), a webcam, and a browser or app with a presentation that accepts Left/Right arrows. This PC already has the necessary Python dependencies; nothing else needs installing for Google Slides.

For a fresh Windows environment, from the project folder:

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe launcher.py
```

On this PC, `.venv` originally referenced a missing Python installation. It was repaired using an official Python 3.11.9 embedded runtime in ignored `.python311/`, with `.venv/pyvenv.cfg` updated and its original saved alongside it. Keep both folders for this local repair. On another machine, create a normal Python 3.11 environment rather than copying this one.

On macOS:

```sh
python3.11 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python launcher.py
```

Grant camera and Accessibility permission to the terminal/editor running Python on macOS. Select Presentation mode and manually focus the slideshow during the three-second delay. The Windows window picker, automatic focus transfer and title guard are not available on macOS.

## Command-line use

`start.bat` with no arguments opens the mode menu. Arguments bypass the menu and go directly to the controller.

```powershell
# Safe practice; no commands sent:
.\.venv\Scripts\python.exe webcam.py --control dry-run

# Google Slides; replace My Deck with a unique portion of its slideshow window title:
.\.venv\Scripts\python.exe webcam.py --camera 0 --backend dshow --control keyboard --window-title "My Deck"

# Probe camera indexes and backends without starting recognition:
.\.venv\Scripts\python.exe webcam.py --diagnose-cameras
```

Keyboard is the default control mode on both platforms. On Windows, use the launcher or provide `--window-title`: Start rejects an unspecified target rather than sending keys to an arbitrary window. The launcher supplies the selected window handle as well as its title. macOS retains manual-focus keyboard control.

`--threshold 0.18 --cooldown 2` reduces required horizontal travel and increases repeat protection. Minimum cooldown is 0.5 seconds. The model path resolves relative to the script, independent of the working directory.

## Troubleshooting

- **Hand tracks but slides do not change:** check that recognition is active, the intended slideshow is selected, and the slideshow accepts physical Right/Left arrows. The browser address bar, editor, notes or another dialog must not have keyboard focus. Click the slideshow if needed; clicking some slides advances them once. If the slideshow opens in a different window after selection, restart the launcher and select that window.
- **Waiting for slideshow:** return to the selected window/tab. It will require a fresh hold-still step before recognizing a swipe.
- **Camera unavailable:** close any old preview, Teams, Zoom or Camera app. Check the USB connection and Windows camera/desktop-app permissions. Try `--camera 1 --backend dshow`, `--backend msmf`, or `--backend any`. [Microsoft camera troubleshooting](https://support.microsoft.com/en-us/windows/hardware/camera/camera-doesn-t-work-in-windows).
- **Multiple matching windows:** close duplicates or use a more specific window title. The controller refuses ambiguous targets.
- **VS Code URI error:** open this project with File > Open Folder, select `.venv\Scripts\python.exe` using Python: Select Interpreter, and use the included safe-preview launch configuration. It sets an absolute workspace-based script path and working directory. This editor issue has not been reproduced here.
- **Control failure:** recognition pauses and shows the error. Resolve the issue and click Start again. PyAutoGUI's corner fail-safe remains enabled.

Camera auto mode tries indexes 0-3, with DirectShow/MSMF/default backend on Windows and AVFoundation/default on macOS. It requires an actual frame rather than only an opened device.

## Validation and live test

```powershell
.\.venv\Scripts\python.exe -m unittest -v
.\.venv\Scripts\python.exe smoke_check.py
```

Twenty-three automated tests cover gesture directions, jitter/vertical rejection, rearming, cooldown, focus transfer, preview-only recovery, monitor coordinates, popout handles, duplicate targets, process/handle identity, diagnostic logging and generic arrow output without PowerPoint COM, plus the optional mocked desktop PowerPoint controller. Imports, model loading and live camera frames have been checked. Camera 0 was confirmed by the user as the intended USB webcam. The user confirmed successful gesture control of a PowerPoint-for-the-web slideshow after the original focus fix.

On the actual two-monitor Windows desktop, the Google Slides target was verified at `(2560, 0, 4480, 1080)` with the preview on monitor 1. After Start, five consecutive foreground samples stayed on Google Slides while the preview rendered. The app logged arrow delivery and the live deck was observed advancing to slide 4. Full one-event-per-gesture and stationary-hand acceptance after the latest focus changes still requires the user's check. Use a deck containing at least three slides and check:

1. One right swipe advances exactly one slide; one left swipe returns exactly one slide. Repeat several times with a hold-still pause between swipes.
2. Holding still for 20 seconds causes no changes.
3. Paused recognition causes no changes.
4. Switching away prevents commands; returning requires a fresh gesture.
5. Observe the app's own behavior at animation steps and the first/last slide boundaries.

`smoke_check.py` briefly processes 30 frames from camera 0, releases it and reports optional PowerPoint COM availability. A missing PowerPoint installation does not affect keyboard control. It does not save images. macOS behavior and the VS Code URI fix remain unverified.

## HCI design

- Visibility: consistent states, hand overlay, target, readiness, cooldown and command feedback.
- User control: starts paused, explicit Start/Pause, preparation delay and multiple exit methods.
- Error prevention: horizontal motion filtering, cooldown, settle-to-rearm and Windows focus protection.
- Recognition over recall: contextual instructions and visible controls.
- Recovery: clear errors, suspended recognition on lost focus, and paused control after delivery errors.

## Optional legacy desktop PowerPoint mode

Project Milestone Progression

Milestone 1 – Project Proposal

Identified the need for hands-free presentation navigation.

Proposed a webcam-based hand gesture recognition system.

Established the initial project goals and interaction requirements.

Milestone 2 – Design and Prototyping

Created a paper prototype of the proposed system.

Designed gesture-based interactions for navigating presentation slides.

Explored interface layout, usability, and visual feedback.

Milestone 3 – Functional Prototype

Implemented real-time webcam capture using OpenCV.

Integrated MediaPipe for hand tracking.

Developed horizontal swipe recognition and keyboard-based slide navigation.

Identified challenges involving gesture accuracy and presentation window focus.

Milestone 4 – Final Implementation

Implemented an improved interactive dashboard with real-time visual feedback.

Added Start, Pause, Focus Slides, and Exit controls.

Improved gesture recognition through cooldowns, movement filtering, and rearming.

Implemented Windows window targeting and dual-monitor support.

Supported Google Slides and PowerPoint for the web.

Added 23 automated tests, diagnostic tools, and troubleshooting documentation.

Recorded the final project demonstration.

Project Team

Darwin Loftin

Gage Zangs

Tawanda

University of Nebraska Omaha — Human-Computer Interaction, Fall 2026.

The existing Windows COM controller is preserved for compatibility, but is not needed for Google Slides or generic keyboard control. It is only selected explicitly with `--control powerpoint`. It binds to one running slideshow, skips hidden slides, respects normal slide ranges, clamps boundaries and verifies slide indexes. Named custom shows are rejected. Actual desktop COM navigation has not been verified on this PC because desktop PowerPoint is not installed. `check_powerpoint.py` and its optional `--test-navigation` flag are for that mode only.
