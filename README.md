# VB6 HiRes Timer

A windowless, high-resolution (1 ms) timer class for Visual Basic 6.

It works like VB's own Timer control, but needs no form, and it ticks at the interval you ask for:
VB's Timer control (and `SetTimer`) cannot go below 10 ms and moves in 15.6 ms steps.
Set `Interval` to 1 ms and you get 1000 ticks per second.

The code is meant to be copied into your own VB6 projects: add `HiResTimer.cls` and `modHiResTimer.bas`, and that's it.
No external dependencies or runtime modules.

Key points
- Event-driven: raises a `Timer` event on your program's own thread, just like the Timer control.
- About 1 ms resolution, measured on Windows XP, 10 and 11.
- Any number of timers: all `HiResTimer` objects share one multimedia timer, so the limit of 16 multimedia timers per process does not apply.
- Ticks do not pile up: when your program is busy, missed ticks are skipped, like `WM_TIMER`.
- No drift: deadlines are absolute, so 1000 ticks of 1 ms take one second.
- Safe to stop, restart, change or release the timer inside its own `Timer` event.

---

## Requirements

- Visual Basic 6
- Windows 2000 or later for 1 ms resolution. Older systems fall back to `SetTimer` and its 10-16 ms steps.

---

## Usage

```vb
Private WithEvents tmr As HiResTimer

Private Sub Form_Load()
   Set tmr = New HiResTimer
   tmr.Interval = 5        ' ms
   tmr.Enabled = True
End Sub

Private Sub tmr_Timer()
   ' Runs every 5 ms.
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set tmr = Nothing       ' stops the timer
End Sub
```

---

## Design Overview

- Class `HiResTimer` exposes:
  - Event: `Timer()` — raised every `Interval` milliseconds while the timer is enabled.
  - Properties:
    - `Interval As Long` — in milliseconds. 0 (the default) stops the timer.
    - `Enabled As Boolean` — starts or stops the timer (False by default).
- Module `modHiResTimer` does the work:
  - One multimedia one-shot timer (`timeSetEvent`) is set for whichever `HiResTimer` is due next.
  - Its callback runs on a system thread, where VB code must not run. So the callback is a small
    machine-code thunk that only posts a message to a hidden message-only window. The window procedure
    raises the `Timer` events on your program's thread and sets the next one-shot.
  - While any timer runs, `timeBeginPeriod(1)` asks Windows for 1 ms timing.
  - Windows 11 stops honoring `timeBeginPeriod` for a process whose windows are all invisible (a tray
    program, for example). The module opts out of that with `SetProcessInformation`
    (`PROCESS_POWER_THROTTLING_IGNORE_TIMER_RESOLUTION`).
  - The hidden window exists only while a timer runs.

---

## Best practices and tips

- Keep the `Timer` event short. A handler that takes longer than the interval just gets fewer ticks.
- Errors raised inside the `Timer` event are ignored, so handle them in the event itself.
- While any `HiResTimer` runs, Windows keeps 1 ms timing, which costs a little power on laptops. Disable timers you don't need.
- Do not press End in the IDE while a timer runs: VB6 skips `Class_Terminate`, so the timer is never stopped and the IDE may crash. Disable the timers (or close the forms) first.
- `HiResTimer` is a private class (`VB_Exposed = False`). To expose it from an ActiveX DLL, set its Instancing to MultiUse.

---

## License

[MIT License](LICENSE)  
Copyright © Ubehage

---

## Credits

Created by Ubehage  

[GitHub Profile](https://github.com/Ubehage)
