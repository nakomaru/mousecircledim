# MouseCircleDim

A small Windows tray app with two features:

- A click-through topmost ring that follows the cursor, with color-coded click ripples (left / right / middle).
- A global screen dimmer that scales each display's hardware gamma ramp, so it dims everything on screen, the cursor included, without touching composition: fullscreen flip and G-SYNC/VRR keep working.

Dimming past what Windows allows by default (about 50%) needs `GdiIcmGammaRange` (REG_DWORD) set to `256` under `HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ICM`. The first time Windows refuses a dim level, the app offers to set it for you; so do **Allow deeper dimming…** in the tray menu and the settings window, which show while it isn't set. It's a one-time change that needs administrator rights, so nothing is written unless you say yes there and again at Windows' administrator prompt. It takes effect after you sign out and back in. Everything else (reapplying gamma, the startup delay) happens on its own without asking. To set it by hand:

```
reg add "HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ICM" /v GdiIcmGammaRange /t REG_DWORD /d 256 /f
```

Drivers can drop the gamma ramp when monitors sleep and wake, after a resume, at unlock, or when a display reconnects. The app reapplies it after each of those events (right away and again over the next few seconds), and checks every 2 seconds while dimmed for a display whose ramp was reset to normal. A ramp that another program set on purpose, such as a game's brightness or Night light, is left alone.

At launch, the app waits 5 seconds (`STARTUP_DELAY` under `[dim]`, 0 to turn it off) before restoring the last dim level, and a notification says so. Clicking the tray icon during that wait cancels it and stays undimmed, so a level set too dark can't lock you out. Quitting, or a crash in the app's main thread, restores normal gamma; a killed process leaves the displays dimmed until the next start, a display mode change, or a restart.

Both run from a single tray icon. The tray menu lets you pick a dim level, toggle the mouse circle on/off, open a settings window, and quit. Left-clicking the tray icon toggles dim between 0 and the last level.

## Settings

Picking **Edit settings…** from the tray menu opens a live settings window for the cursor ring — colors (idle / left / right / middle), ring radius, thickness, alpha gradient, halo, ripple thickness / growth / duration, and target FPS, plus the startup delay and whether deeper dimming is allowed. Changes apply immediately and are written to `mousecircledim.ini` next to the script, so they persist across runs. The INI is auto-created with defaults on first launch; deleting it restores defaults.

## Running

```
pythonw mousecircledim.pyw
```

When the cursor has been still for half a second, the ring stops polling and sleeps until the mouse moves (raw mouse input), so it costs next to nothing while idle. Under `pythonw`, errors go to `mousecircledim.log` next to the script.

`dev/selfcheck.py` reads each display's gamma ramp and measures the ring's idle wakeups, CPU and cache size without changing anything; run it with the venv's Python.

On first run it bootstraps a venv at `~/venvs/.venv_mousecircledim` and installs `pywin32`, `Pillow`, and `pystray`.

Windows only.

## License

CC0 1.0