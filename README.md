# MouseCircleDim

A small Windows tray app with two features:

- A click-through topmost ring that follows the cursor, with color-coded click ripples (left / right / middle).
- A global screen dimmer that scales each display's hardware gamma ramp, so it dims everything on screen, the cursor included, without touching composition: fullscreen flip and G-SYNC/VRR keep working.

Dimming past what Windows allows by default needs `GdiIcmGammaRange` (REG_DWORD) set to `256` under `HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ICM`, then a restart:

```
reg add "HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ICM" /v GdiIcmGammaRange /t REG_DWORD /d 256 /f
```

Without it, the tray shows a notification the first time a ramp is refused. A run that ends without Quit (a crash or a killed process) leaves the displays dimmed until the next start, a display mode change, or a restart.

Both run from a single tray icon. The tray menu lets you pick a dim level, toggle the mouse circle on/off, open a settings window, and quit. Left-clicking the tray icon toggles dim between 0 and the last level.

## Settings

Picking **Edit settings…** from the tray menu opens a live settings window for the cursor ring — colors (idle / left / right / middle), ring radius, thickness, alpha gradient, halo, ripple thickness / growth / duration, and target FPS. Changes apply immediately and are written to `mousecircledim.ini` next to the script, so they persist across runs. The INI is auto-created with defaults on first launch; deleting it restores defaults.

## Running

```
pythonw mousecircledim.pyw
```

On first run it bootstraps a venv at `~/venvs/.venv_mousecircledim` and installs `pywin32`, `Pillow`, and `pystray`.

Windows only.

## License

CC0 1.0