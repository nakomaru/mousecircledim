"""MouseCircleDim: cursor highlighter + global screen dimmer in one tray app.

Combines MouseCircle (click-through cursor ring with click ripples) and a
dimmer that scales each display's hardware gamma ramp. Single tray icon
exposes dim levels, a mouse-circle toggle, and quit.
"""

# venv bootstrap
import os
import sys
from pathlib import Path

VENV_DIR = Path.home() / "venvs" / ".venv_mousecircledim"
REQUIREMENTS = ["pywin32", "Pillow", "pystray"]


def _bootstrap():
    if os.name != "nt":
        sys.exit("MouseCircleDim only runs on Windows.")
    try:
        in_venv = Path(sys.prefix).resolve() == VENV_DIR.resolve()
    except OSError:
        in_venv = False
    if in_venv:
        return
    py = VENV_DIR / "Scripts" / "python.exe"
    pyw = VENV_DIR / "Scripts" / "pythonw.exe"
    if not py.exists():
        import venv
        import subprocess
        print(f"Creating venv at {VENV_DIR}...", flush=True)
        VENV_DIR.parent.mkdir(parents=True, exist_ok=True)
        venv.create(VENV_DIR, with_pip=True)
        subprocess.check_call([
            str(py), "-m", "pip", "install", "--quiet",
            "--disable-pip-version-check", *REQUIREMENTS,
        ])
    target = pyw if pyw.exists() else py
    os.execv(str(target), [str(target), os.path.abspath(__file__), *sys.argv[1:]])


_bootstrap()


def _setup_log():
    """pythonw gives no stderr (sys.stderr is None), so every
    sys.stderr.write would raise inside the except blocks meant to report
    errors, which can end the mouse-circle thread. Send it to a small log
    file next to the script instead."""
    if sys.stderr is not None:
        return
    path = Path(__file__).resolve().parent / "mousecircledim.log"
    try:
        mode = "w" if path.exists() and path.stat().st_size > 256 * 1024 else "a"
        sys.stderr = open(path, mode, encoding="utf-8", buffering=1)
    except OSError:
        sys.stderr = open(os.devnull, "w")


_setup_log()

# real imports
import configparser
import ctypes
import threading
import time
import tkinter as tk
import winreg
from tkinter import font as tkfont, messagebox
from ctypes import (
    POINTER, Structure, WINFUNCTYPE, byref, c_int, c_ubyte, c_void_p, wintypes,
)

import win32api
import win32con
from PIL import Image, ImageChops, ImageDraw, ImageTk
import pystray

user32 = ctypes.windll.user32
gdi32 = ctypes.windll.gdi32
kernel32 = ctypes.windll.kernel32
wtsapi32 = ctypes.windll.wtsapi32

# DPI awareness
try:
    user32.SetProcessDpiAwarenessContext.argtypes = [c_void_p]
    user32.SetProcessDpiAwarenessContext.restype = c_int
    user32.SetProcessDpiAwarenessContext(c_void_p(-4))  # per-monitor v2
except (AttributeError, OSError):
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        user32.SetProcessDPIAware()


# Win32 constants
WS_EX_LAYERED = 0x00080000
WS_EX_TRANSPARENT = 0x00000020
WS_EX_TOOLWINDOW = 0x00000080
WS_EX_NOACTIVATE = 0x08000000
WS_EX_TOPMOST = 0x00000008
WS_POPUP = 0x80000000
ULW_ALPHA = 0x00000002
AC_SRC_OVER = 0
AC_SRC_ALPHA = 1
SW_HIDE = 0
SW_SHOWNOACTIVATE = 4
HWND_TOPMOST = -1
SWP_NOMOVE = 0x0002
SWP_NOSIZE = 0x0001
SWP_NOACTIVATE = 0x0010
SWP_NOZORDER = 0x0004
SWP_NOREDRAW = 0x0008
WM_DESTROY = 0x0002
WM_DISPLAYCHANGE = 0x007E
WM_WTSSESSION_CHANGE = 0x02B1
DISPLAY_DEVICE_ATTACHED_TO_DESKTOP = 0x00000001
WTS_SESSION_LOCK = 0x7
WTS_SESSION_UNLOCK = 0x8
NOTIFY_FOR_THIS_SESSION = 0
BI_RGB = 0
DIB_RGB_COLORS = 0
PM_REMOVE = 0x0001
WM_QUIT = 0x0012
WM_USER = 0x0400
WM_APP_EXIT = WM_USER + 1
# Posted by other threads only to wake the mouse-circle thread from its wait.
WM_APP_WAKE = WM_USER + 2
WM_INPUT = 0x00FF
WM_POWERBROADCAST = 0x0218
WM_DEVICECHANGE = 0x0219
PBT_APMRESUMESUSPEND = 0x0007
PBT_APMRESUMEAUTOMATIC = 0x0012
PBT_POWERSETTINGCHANGE = 0x8013
DBT_DEVNODES_CHANGED = 0x0007
DEVICE_NOTIFY_WINDOW_HANDLE = 0
RIDEV_REMOVE = 0x00000001
RIDEV_INPUTSINK = 0x00000100
QS_ALLINPUT = 0x04FF  # includes QS_RAWINPUT
MWMO_INPUTAVAILABLE = 0x0004
INFINITE = 0xFFFFFFFF


# ctypes structs
class BITMAPINFOHEADER(Structure):
    _fields_ = [
        ("biSize", wintypes.DWORD), ("biWidth", wintypes.LONG),
        ("biHeight", wintypes.LONG), ("biPlanes", wintypes.WORD),
        ("biBitCount", wintypes.WORD), ("biCompression", wintypes.DWORD),
        ("biSizeImage", wintypes.DWORD), ("biXPelsPerMeter", wintypes.LONG),
        ("biYPelsPerMeter", wintypes.LONG), ("biClrUsed", wintypes.DWORD),
        ("biClrImportant", wintypes.DWORD),
    ]


class BITMAPINFO(Structure):
    _fields_ = [("bmiHeader", BITMAPINFOHEADER), ("bmiColors", wintypes.DWORD * 3)]


class BLENDFUNCTION(Structure):
    _fields_ = [
        ("BlendOp", c_ubyte), ("BlendFlags", c_ubyte),
        ("SourceConstantAlpha", c_ubyte), ("AlphaFormat", c_ubyte),
    ]


class POINT(Structure):
    _fields_ = [("x", wintypes.LONG), ("y", wintypes.LONG)]


class SIZE(Structure):
    _fields_ = [("cx", wintypes.LONG), ("cy", wintypes.LONG)]


class MSG(Structure):
    _fields_ = [
        ("hwnd", wintypes.HWND), ("message", wintypes.UINT),
        ("wParam", wintypes.WPARAM), ("lParam", wintypes.LPARAM),
        ("time", wintypes.DWORD), ("pt", POINT),
    ]


class WNDCLASS(Structure):
    _fields_ = [
        ("style", wintypes.UINT), ("lpfnWndProc", c_void_p),
        ("cbClsExtra", c_int), ("cbWndExtra", c_int),
        ("hInstance", wintypes.HINSTANCE), ("hIcon", wintypes.HICON),
        ("hCursor", wintypes.HANDLE), ("hbrBackground", wintypes.HBRUSH),
        ("lpszMenuName", wintypes.LPCWSTR), ("lpszClassName", wintypes.LPCWSTR),
    ]


class DISPLAY_DEVICEW(Structure):
    _fields_ = [
        ("cb", wintypes.DWORD), ("DeviceName", wintypes.WCHAR * 32),
        ("DeviceString", wintypes.WCHAR * 128), ("StateFlags", wintypes.DWORD),
        ("DeviceID", wintypes.WCHAR * 128), ("DeviceKey", wintypes.WCHAR * 128),
    ]


class GUID(Structure):
    _fields_ = [
        ("Data1", wintypes.DWORD), ("Data2", wintypes.WORD),
        ("Data3", wintypes.WORD), ("Data4", c_ubyte * 8),
    ]


class POWERBROADCAST_SETTING(Structure):
    _fields_ = [("PowerSetting", GUID), ("DataLength", wintypes.DWORD),
                ("Data", wintypes.DWORD)]


class RAWINPUTDEVICE(Structure):
    _fields_ = [
        ("usUsagePage", wintypes.USHORT), ("usUsage", wintypes.USHORT),
        ("dwFlags", wintypes.DWORD), ("hwndTarget", wintypes.HWND),
    ]


# Monitor on / off / dimmed, sent when the display powers down or wakes.
GUID_CONSOLE_DISPLAY_STATE = GUID(
    0x6FE69556, 0x704A, 0x47A0,
    (c_ubyte * 8)(0x8F, 0x24, 0xC2, 0x8D, 0x93, 0x6F, 0xDA, 0x47))
DISPLAY_STATE_ON = 1


WNDPROC = WINFUNCTYPE(c_void_p, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)

user32.DefWindowProcW.restype = c_void_p
user32.DefWindowProcW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
user32.CreateWindowExW.restype = wintypes.HWND
user32.CreateWindowExW.argtypes = [
    wintypes.DWORD, wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD,
    c_int, c_int, c_int, c_int,
    wintypes.HWND, wintypes.HMENU, wintypes.HINSTANCE, wintypes.LPVOID,
]
user32.RegisterClassW.argtypes = [POINTER(WNDCLASS)]
user32.UpdateLayeredWindow.argtypes = [
    wintypes.HWND, wintypes.HDC, POINTER(POINT), POINTER(SIZE),
    wintypes.HDC, POINTER(POINT), wintypes.DWORD,
    POINTER(BLENDFUNCTION), wintypes.DWORD,
]
user32.UpdateLayeredWindow.restype = wintypes.BOOL
user32.GetDC.argtypes = [wintypes.HWND]
user32.GetDC.restype = wintypes.HDC
user32.ReleaseDC.argtypes = [wintypes.HWND, wintypes.HDC]
user32.SetWindowPos.argtypes = [wintypes.HWND, wintypes.HWND, c_int, c_int, c_int, c_int, wintypes.UINT]
gdi32.CreateCompatibleDC.argtypes = [wintypes.HDC]
gdi32.CreateCompatibleDC.restype = wintypes.HDC
gdi32.CreateDIBSection.argtypes = [
    wintypes.HDC, POINTER(BITMAPINFO), wintypes.UINT,
    POINTER(c_void_p), wintypes.HANDLE, wintypes.DWORD,
]
gdi32.CreateDIBSection.restype = wintypes.HBITMAP
gdi32.SelectObject.argtypes = [wintypes.HDC, wintypes.HGDIOBJ]
gdi32.SelectObject.restype = wintypes.HGDIOBJ
gdi32.DeleteDC.argtypes = [wintypes.HDC]
gdi32.DeleteObject.argtypes = [wintypes.HGDIOBJ]
wtsapi32.WTSRegisterSessionNotification.argtypes = [wintypes.HWND, wintypes.DWORD]
wtsapi32.WTSUnRegisterSessionNotification.argtypes = [wintypes.HWND]
user32.EnumDisplayDevicesW.argtypes = [
    wintypes.LPCWSTR, wintypes.DWORD, POINTER(DISPLAY_DEVICEW), wintypes.DWORD,
]
user32.EnumDisplayDevicesW.restype = wintypes.BOOL
gdi32.CreateDCW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.LPCWSTR, c_void_p]
gdi32.CreateDCW.restype = wintypes.HDC
gdi32.SetDeviceGammaRamp.argtypes = [wintypes.HDC, c_void_p]
gdi32.SetDeviceGammaRamp.restype = wintypes.BOOL
gdi32.GetDeviceGammaRamp.argtypes = [wintypes.HDC, c_void_p]
gdi32.GetDeviceGammaRamp.restype = wintypes.BOOL
user32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
user32.RegisterPowerSettingNotification.argtypes = [
    wintypes.HANDLE, POINTER(GUID), wintypes.DWORD]
user32.RegisterPowerSettingNotification.restype = c_void_p
user32.UnregisterPowerSettingNotification.argtypes = [c_void_p]
user32.RegisterRawInputDevices.argtypes = [
    POINTER(RAWINPUTDEVICE), wintypes.UINT, wintypes.UINT]
user32.RegisterRawInputDevices.restype = wintypes.BOOL
user32.MsgWaitForMultipleObjectsEx.argtypes = [
    wintypes.DWORD, c_void_p, wintypes.DWORD, wintypes.DWORD, wintypes.DWORD]
user32.MsgWaitForMultipleObjectsEx.restype = wintypes.DWORD


# USER SETTINGS
# Defaults; overridden by INI at INI_PATH (same folder as this script).
INI_PATH = Path(__file__).resolve().parent / "mousecircledim.ini"

_DEFAULTS = {
    "circle": {
        "IDLE_COLOR":         "0.80, 0.95, 0.95",
        "LEFT_CLICK_COLOR":   "0.50, 0.85, 0.30",
        "RIGHT_CLICK_COLOR":  "0.85, 0.30, 0.20",
        "MIDDLE_CLICK_COLOR": "0.40, 0.55, 0.90",
        "RING_RADIUS":       "41",
        "RING_THICKNESS":    "6",
        "RING_ALPHA_CENTER": "0.50",
        "RING_ALPHA_EDGE":   "0.40",
        "HALO_ENABLED":          "true",
        "HALO_THICKNESS_FACTOR": "2",
        "HALO_COLOR_SCALE":      "0.40",
        "HALO_ALPHA_INNER":      "0.50",
        "HALO_ALPHA_OUTER":      "0.15",
        "RING_ENABLED":      "true",
        "RIPPLE_ENABLED":    "true",
        "RIPPLE_THICKNESS":  "3",
        "RIPPLE_SIZE_FACTOR": "2.0",
        "RIPPLE_DURATION":   "1.0",
        "TARGET_FPS": "120",
        "ENABLED":    "true",
    },
    "dim": {
        "LEVELS": "90, 85, 80, 70, 60, 50, 40, 30, 20, 10, 0",
        "LAST_LEVEL": "0",
        "LAST_NONZERO": "30",
        # Seconds to wait at launch before fading back to LAST_LEVEL, so a
        # level set too dark can still be cancelled. 0 applies it at once.
        "STARTUP_DELAY": "5",
    },
}

# Fixed layout constants (not user-configurable).
PADDING = 1
TOPMOST_REASSERT_INTERVAL = 0.5
# Cap on a ring's outer extent in px; bounds every window and the 3x
# supersample buffer in aa_ring.
MAX_RING_EXTENT = 512
# Byte budget for cached ripple frames across all colors; frames past it are
# rendered on demand.
RIPPLE_CACHE_BUDGET = 64 * 1024 * 1024
RIPPLE_POOL_MAX = 8
# Ripple frames are cropped to the ring at that frame, with the side rounded
# up to a multiple of this (plus 1, to stay odd), so a few shared scratch
# DIBs cover every frame size.
RIPPLE_SIZE_STEP = 8
# With nothing moving for this long, the mouse-circle thread stops polling at
# TARGET_FPS and sleeps until raw mouse input (or IDLE_POLL_INTERVAL, which
# catches pen, touch and programmatic cursor moves) wakes it.
IDLE_AFTER = 0.5
IDLE_POLL_INTERVAL = 0.1
# Gamma: displays are checked this often while dimmed, and a display event
# (monitor wake, resume, unlock, mode change) reapplies the ramp at each of
# these offsets, since drivers can reset it a few seconds after the event.
GAMMA_WATCH_MS = 2000
GAMMA_REAPPLY_OFFSETS_MS = (0, 1000, 3000, 8000)
STARTUP_DELAY_MAX = 60
ICM_KEY = r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\ICM"
GAMMA_RANGE_VALUE = "GdiIcmGammaRange"
GAMMA_RANGE_WANTED = 256

# Editable [circle] settings: (key, label, kind, min, max, step), kind one of
# "int" | "f1" | "f2" | "bool" | "color". Each is loaded into a module global
# named after its key, clamped to [min, max].
CIRCLE_FIELDS = [
    ("IDLE_COLOR",            "Idle color (R G B)",    "color", 0.0, 1.0, 0.05),
    ("LEFT_CLICK_COLOR",      "Left-click color",      "color", 0.0, 1.0, 0.05),
    ("RIGHT_CLICK_COLOR",     "Right-click color",     "color", 0.0, 1.0, 0.05),
    ("MIDDLE_CLICK_COLOR",    "Middle-click color",    "color", 0.0, 1.0, 0.05),
    ("RING_ENABLED",          "Ring enabled",          "bool",  None, None, None),
    ("RING_RADIUS",           "Ring radius (px)",      "int",   1,   500, 1),
    ("RING_THICKNESS",        "Ring thickness (px)",   "int",   1,    60, 1),
    ("RING_ALPHA_CENTER",     "Ring alpha (center)",   "f2",    0.0, 1.0, 0.05),
    ("RING_ALPHA_EDGE",       "Ring alpha (edge)",     "f2",    0.0, 1.0, 0.05),
    ("HALO_ENABLED",          "Halo enabled",          "bool",  None, None, None),
    ("HALO_THICKNESS_FACTOR", "Halo thickness ×",      "int",   1,    10, 1),
    ("HALO_COLOR_SCALE",      "Halo color scale",      "f2",    0.0, 1.0, 0.05),
    ("HALO_ALPHA_INNER",      "Halo alpha (inner)",    "f2",    0.0, 1.0, 0.05),
    ("HALO_ALPHA_OUTER",      "Halo alpha (outer)",    "f2",    0.0, 1.0, 0.05),
    ("RIPPLE_ENABLED",        "Ripple enabled",        "bool",  None, None, None),
    ("RIPPLE_THICKNESS",      "Ripple thickness (px)", "int",   1,    40, 1),
    ("RIPPLE_SIZE_FACTOR",    "Ripple size ×",         "f1",    1.0, 10.0, 0.1),
    ("RIPPLE_DURATION",       "Ripple duration (s)",   "f1",    0.1, 10.0, 0.1),
    ("TARGET_FPS",            "Target FPS",            "int",   15,  240, 5),
]

_cfg = configparser.ConfigParser()
for sec, opts in _DEFAULTS.items():
    _cfg[sec] = dict(opts)
if INI_PATH.exists():
    try:
        _cfg.read(INI_PATH, encoding="utf-8")
    except Exception as e:
        sys.stderr.write(f"failed to read {INI_PATH}: {e}\n")

# Migrate / prune legacy keys.
if _cfg.has_section("circle"):
    if _cfg["circle"].get("RIPPLE_GROWTH") is not None:
        if "RIPPLE_SIZE_FACTOR" not in _cfg["circle"]:
            _cfg["circle"]["RIPPLE_SIZE_FACTOR"] = _cfg["circle"]["RIPPLE_GROWTH"]
        _cfg["circle"].pop("RIPPLE_GROWTH", None)
    _cfg["circle"].pop("PADDING", None)


def _tuple(s):
    return tuple(float(x.strip()) for x in s.split(","))


def _int_list(s):
    return [int(x.strip()) for x in s.split(",") if x.strip()]


def _clamp(v, lo, hi):
    return max(lo, min(hi, v))


def _read_circle():
    """Parse [circle] per CIRCLE_FIELDS. Raises ValueError on bad input."""
    c = _cfg["circle"]
    values = {}
    for key, _label, kind, lo, hi, _step in CIRCLE_FIELDS:
        if kind == "color":
            rgb = (_tuple(c[key]) + (0.0, 0.0, 0.0))[:3]
            values[key] = tuple(_clamp(v, lo, hi) for v in rgb)
        elif kind == "bool":
            values[key] = c.getboolean(key)
        elif kind == "int":
            values[key] = _clamp(c.getint(key), lo, hi)
        else:
            values[key] = _clamp(c.getfloat(key), lo, hi)
    return values


CIRCLE_ENABLED = _cfg["circle"].getboolean("ENABLED")

LEVELS = _int_list(_cfg["dim"]["LEVELS"])
INITIAL_LEVEL = _cfg["dim"].getint("LAST_LEVEL")
INITIAL_NONZERO = _cfg["dim"].getint("LAST_NONZERO")
try:
    STARTUP_DELAY = _clamp(_cfg["dim"].getint("STARTUP_DELAY"), 0, STARTUP_DELAY_MAX)
except ValueError:
    STARTUP_DELAY = int(_DEFAULTS["dim"]["STARTUP_DELAY"])


def _save_ini():
    try:
        with open(INI_PATH, "w", encoding="utf-8") as f:
            _cfg.write(f)
    except Exception as e:
        sys.stderr.write(f"failed to write {INI_PATH}: {e}\n")


# Ensure INI exists on first run so users can find/edit it.
if not INI_PATH.exists():
    _save_ini()


# DERIVED
def _u8(x):
    return max(0, min(255, int(round(x * 255))))


def _rgb255(c):
    return tuple(_u8(v) for v in c)


def _odd(n):
    n = max(1, int(round(n)))
    return n if n % 2 == 1 else n + 1


def _stroke_extent(thickness):
    halo_t = thickness * HALO_THICKNESS_FACTOR if HALO_ENABLED else 0
    return max(thickness, halo_t) / 2


def _fit_radius(radius, thickness):
    return max(0, min(radius, MAX_RING_EXTENT - _stroke_extent(thickness)))


def _window_size(radius, thickness):
    return _odd((radius + _stroke_extent(thickness) + PADDING) * 2)


def _ripple_frame_count():
    return max(1, int(round(RIPPLE_DURATION * TARGET_FPS)))


def _ripple_progress(frame_idx, frame_count):
    """(radius, fade) of a ripple at a frame: the ring eases in from
    RIPPLE_RADIUS toward the cursor while it fades out."""
    t = frame_idx / frame_count
    progress = 1 - (1 - (t - 1) ** 2) ** 0.5
    return int(RIPPLE_RADIUS * progress), max(0.0, 1.0 - t)


def _ripple_frame_size(radius):
    # radius + 1: aa_ring's tile has 2 px of margin to PADDING's 1, and the
    # tile must fit inside the frame to land on the same pixel grid as a
    # full-size frame would.
    s = _window_size(radius + 1, RIPPLE_THICKNESS)
    s = -(-s // RIPPLE_SIZE_STEP) * RIPPLE_SIZE_STEP + 1
    return min(s, RIPPLE_WINDOW_SIZE)


_IDLE_RGB = _LEFT_RGB = _RIGHT_RGB = _MIDDLE_RGB = (0, 0, 0)
_RING_ALPHA_CENTER_U8 = _RING_ALPHA_EDGE_U8 = 0
_HALO_ALPHA_INNER_U8 = _HALO_ALPHA_OUTER_U8 = 0
CURSOR_RADIUS = RIPPLE_RADIUS = 0
CURSOR_WINDOW_SIZE = 0
RIPPLE_WINDOW_SIZE = 0


def recompute_derived():
    global _IDLE_RGB, _LEFT_RGB, _RIGHT_RGB, _MIDDLE_RGB
    global _RING_ALPHA_CENTER_U8, _RING_ALPHA_EDGE_U8
    global _HALO_ALPHA_INNER_U8, _HALO_ALPHA_OUTER_U8
    global CURSOR_RADIUS, RIPPLE_RADIUS
    global CURSOR_WINDOW_SIZE, RIPPLE_WINDOW_SIZE
    _IDLE_RGB   = _rgb255(IDLE_COLOR)
    _LEFT_RGB   = _rgb255(LEFT_CLICK_COLOR)
    _RIGHT_RGB  = _rgb255(RIGHT_CLICK_COLOR)
    _MIDDLE_RGB = _rgb255(MIDDLE_CLICK_COLOR)
    _RING_ALPHA_CENTER_U8 = _u8(RING_ALPHA_CENTER)
    _RING_ALPHA_EDGE_U8   = _u8(RING_ALPHA_EDGE)
    _HALO_ALPHA_INNER_U8  = _u8(HALO_ALPHA_INNER)
    _HALO_ALPHA_OUTER_U8  = _u8(HALO_ALPHA_OUTER)
    CURSOR_RADIUS = _fit_radius(RING_RADIUS, RING_THICKNESS)
    RIPPLE_RADIUS = _fit_radius(RING_RADIUS * RIPPLE_SIZE_FACTOR, RIPPLE_THICKNESS)
    CURSOR_WINDOW_SIZE = _window_size(CURSOR_RADIUS, RING_THICKNESS)
    RIPPLE_WINDOW_SIZE = _window_size(RIPPLE_RADIUS, RIPPLE_THICKNESS)


def load_circle_settings():
    """Load [circle] into module globals and recompute derived values.
    Returns True if CURSOR_WINDOW_SIZE changed. Raises ValueError on an
    unparsable setting, leaving the globals untouched."""
    old_size = CURSOR_WINDOW_SIZE
    globals().update(_read_circle())
    recompute_derived()
    return CURSOR_WINDOW_SIZE != old_size


try:
    load_circle_settings()
except ValueError as e:
    sys.stderr.write(f"invalid circle setting, using defaults: {e}\n")
    _cfg["circle"].update(_DEFAULTS["circle"])
    load_circle_settings()


# icons
def make_tray_icon(size=64):
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    pad = 4
    stroke = max(2, size // 24)
    off = size // 4
    green = (124, 255, 121, 255)
    body_box = (pad, pad, size - pad, size - pad)
    # inner crescent inset from the green ring so they don't overlap
    inset = pad + stroke + 2
    cb = (inset, inset, size - inset, size - inset)
    cut_box = (cb[0] + off, cb[1] - 2, cb[2] + off, cb[3] - 2)
    shape_mask = Image.new("L", (size, size), 0)
    sd = ImageDraw.Draw(shape_mask)
    sd.ellipse(cb, fill=255)
    sd.ellipse(cut_box, fill=0)
    crescent = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    crescent.paste((230, 230, 245, 255), mask=shape_mask)
    img.alpha_composite(crescent)
    # green outer ring
    ImageDraw.Draw(img).ellipse(body_box, outline=green, width=stroke)
    return img


# ring drawing
def aa_ring(img, cx, cy, radius, thickness, rgb, alpha_center, alpha_edge,
            halo_rgb=None, halo_thickness=0,
            halo_alpha_inner=0, halo_alpha_outer=0):
    if radius <= 0 or thickness <= 0:
        return
    scale = 3
    t_half = thickness / 2
    quart = thickness / 4
    halo = ((halo_thickness - thickness) / 2
            if halo_rgb and halo_thickness > thickness else 0.0)
    h_half = halo / 2
    outer_extent = radius + t_half + halo
    box = int((outer_extent + 2) * 2 * scale)
    tile = Image.new("RGBA", (box, box), (0, 0, 0, 0))
    td = ImageDraw.Draw(tile)
    c = box // 2

    bands = []
    r = radius + t_half + halo
    if halo > 0:
        bands.append((r, r - h_half, halo_rgb, halo_alpha_outer)); r -= h_half
        bands.append((r, r - h_half, halo_rgb, halo_alpha_inner)); r -= h_half
    bands.append((r, r - quart, rgb, alpha_edge)); r -= quart
    bands.append((r, r - 2 * quart, rgb, alpha_center)); r -= 2 * quart
    bands.append((r, r - quart, rgb, alpha_edge)); r -= quart
    if halo > 0:
        bands.append((r, r - h_half, halo_rgb, halo_alpha_inner)); r -= h_half
        bands.append((r, max(0, r - h_half), halo_rgb, halo_alpha_outer))

    for r_out, r_in, color, alpha in bands:
        if r_out <= 0 or alpha <= 0:
            continue
        ro = r_out * scale
        td.ellipse([c - ro, c - ro, c + ro, c + ro], fill=color + (alpha,))
        if r_in > 0:
            ri = r_in * scale
            td.ellipse([c - ri, c - ri, c + ri, c + ri], fill=(0, 0, 0, 0))

    tile = tile.resize((box // scale, box // scale), Image.LANCZOS)
    img.alpha_composite(tile, (int(cx - tile.width / 2), int(cy - tile.height / 2)))


def premultiply_bgra(img):
    r, g, b, a = img.split()
    r = ImageChops.multiply(r, a)
    g = ImageChops.multiply(g, a)
    b = ImageChops.multiply(b, a)
    return Image.merge("RGBA", (b, g, r, a)).tobytes("raw", "RGBA")


# layered window
_windows_by_hwnd = {}


@WNDPROC
def _shared_wnd_proc(hwnd, msg, wparam, lparam):
    w = _windows_by_hwnd.get(int(hwnd))
    if w is not None:
        try:
            r = w._handle_msg(msg, wparam, lparam)
        except Exception as e:
            sys.stderr.write(f"window message {msg:#x} failed: {e}\n")
            r = None
        if r is not None:
            return r
    return user32.DefWindowProcW(hwnd, msg, wparam, lparam) or 0


def _new_dib(size):
    """(mem_dc, hbitmap, old_obj, bits_ptr) for a top-down 32bpp size x size DIB."""
    bi = BITMAPINFO()
    bi.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
    bi.bmiHeader.biWidth = size
    bi.bmiHeader.biHeight = -size
    bi.bmiHeader.biPlanes = 1
    bi.bmiHeader.biBitCount = 32
    bi.bmiHeader.biCompression = BI_RGB
    bits_ptr = c_void_p()
    screen_dc = user32.GetDC(None)
    mem_dc = gdi32.CreateCompatibleDC(screen_dc)
    hbitmap = gdi32.CreateDIBSection(
        screen_dc, byref(bi), DIB_RGB_COLORS, byref(bits_ptr), None, 0,
    )
    user32.ReleaseDC(None, screen_dc)
    if not mem_dc or not hbitmap:
        if hbitmap:
            gdi32.DeleteObject(hbitmap)
        if mem_dc:
            gdi32.DeleteDC(mem_dc)
        raise ctypes.WinError()
    old_obj = gdi32.SelectObject(mem_dc, hbitmap)
    return mem_dc, hbitmap, old_obj, bits_ptr


def _free_dib(dib):
    mem_dc, hbitmap, old_obj, _bits = dib
    gdi32.SelectObject(mem_dc, old_obj)
    gdi32.DeleteObject(hbitmap)
    gdi32.DeleteDC(mem_dc)


# Scratch DIBs keyed by side length, shared by every ripple window.
# UpdateLayeredWindow copies the pixels into the window's own surface, so one
# source DIB per size can serve all windows. Used only on the mouse-circle
# thread.
_scratch_dibs = {}


def _scratch_dib(size):
    dib = _scratch_dibs.get(size)
    if dib is None:
        dib = _scratch_dibs[size] = _new_dib(size)
    return dib


def _free_scratch_dibs():
    for dib in _scratch_dibs.values():
        try:
            _free_dib(dib)
        except Exception:
            pass
    _scratch_dibs.clear()


class LayeredWindow:
    CLASS_NAME = "MouseCircleLayered"
    _class_registered = False

    def __init__(self, size, session_notify=False, visible=True, own_dib=True):
        """own_dib=False leaves the window without pixels of its own; every
        update_at must then pass a size, drawn through a shared scratch DIB."""
        self.size = size
        self.hinst = kernel32.GetModuleHandleW(None)
        self.on_session_change = None
        self.on_display_change = None
        self._session_notify = session_notify
        self._power_notify = None
        self._dib = None
        self._pt_dst = POINT(0, 0)
        self._pt_src = POINT(0, 0)
        self._sz = SIZE(size, size)
        self._blend = BLENDFUNCTION(AC_SRC_OVER, 0, 255, AC_SRC_ALPHA)
        if not LayeredWindow._class_registered:
            wc = WNDCLASS()
            wc.style = 0
            wc.lpfnWndProc = ctypes.cast(_shared_wnd_proc, c_void_p)
            wc.hInstance = self.hinst
            wc.lpszClassName = LayeredWindow.CLASS_NAME
            user32.RegisterClassW(byref(wc))
            LayeredWindow._class_registered = True
        ex = (WS_EX_LAYERED | WS_EX_TRANSPARENT | WS_EX_TOOLWINDOW
              | WS_EX_NOACTIVATE | WS_EX_TOPMOST)
        self.hwnd = user32.CreateWindowExW(
            ex, LayeredWindow.CLASS_NAME, "MouseCircle",
            WS_POPUP, 0, 0, size, size,
            None, None, self.hinst, None,
        )
        if not self.hwnd:
            raise ctypes.WinError()
        _windows_by_hwnd[int(self.hwnd)] = self
        if own_dib:
            self._dib = _new_dib(size)
        if session_notify:
            wtsapi32.WTSRegisterSessionNotification(self.hwnd, NOTIFY_FOR_THIS_SESSION)
            self._power_notify = user32.RegisterPowerSettingNotification(
                self.hwnd, byref(GUID_CONSOLE_DISPLAY_STATE), DEVICE_NOTIFY_WINDOW_HANDLE)
        if visible:
            user32.ShowWindow(self.hwnd, SW_SHOWNOACTIVATE)

    def _display_event(self, reason):
        if self.on_display_change:
            self.on_display_change(reason)

    def _handle_msg(self, msg, wparam, lparam):
        if msg == WM_WTSSESSION_CHANGE and self.on_session_change:
            self.on_session_change(int(wparam))
            return 0
        if msg == WM_DISPLAYCHANGE:
            self._display_event("display mode change")
            return 0
        if msg == WM_POWERBROADCAST:
            if wparam == PBT_POWERSETTINGCHANGE and lparam:
                s = ctypes.cast(c_void_p(lparam), POINTER(POWERBROADCAST_SETTING)).contents
                if (bytes(s.PowerSetting) == bytes(GUID_CONSOLE_DISPLAY_STATE)
                        and s.Data == DISPLAY_STATE_ON):
                    self._display_event("monitor on")
            elif wparam in (PBT_APMRESUMESUSPEND, PBT_APMRESUMEAUTOMATIC):
                self._display_event("resume")
            return 1
        if msg == WM_DEVICECHANGE and wparam == DBT_DEVNODES_CHANGED:
            self._display_event("device change")
            return 1
        if msg == WM_APP_WAKE:
            return 0
        if msg == WM_APP_EXIT:
            user32.PostQuitMessage(0)
            return 0
        if msg == WM_DESTROY and self._session_notify:
            user32.PostQuitMessage(0)
            return 0
        return None

    def update_at(self, top_left_x, top_left_y, rgba_bytes, size=None):
        """Show premultiplied BGRA pixels. size=None uses the window's own
        DIB; any other size goes through a shared scratch DIB and resizes
        the window to it."""
        if size is None:
            size = self.size
            mem_dc, _h, _o, bits = self._dib
        else:
            mem_dc, _h, _o, bits = _scratch_dib(size)
        ctypes.memmove(bits, rgba_bytes, size * size * 4)
        self._pt_dst.x = top_left_x
        self._pt_dst.y = top_left_y
        self._sz.cx = self._sz.cy = size
        # hdcDst NULL: the screen's default palette, same as GetDC(None) here.
        user32.UpdateLayeredWindow(
            self.hwnd, None, byref(self._pt_dst), byref(self._sz),
            mem_dc, byref(self._pt_src), 0, byref(self._blend), ULW_ALPHA,
        )

    def update_at_cursor(self, cursor_x, cursor_y, rgba_bytes):
        self.update_at(cursor_x - self.size // 2, cursor_y - self.size // 2, rgba_bytes)

    def move_to(self, top_left_x, top_left_y):
        user32.SetWindowPos(
            self.hwnd, wintypes.HWND(0), top_left_x, top_left_y, 0, 0,
            SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOREDRAW,
        )

    def move_to_cursor(self, cursor_x, cursor_y):
        self.move_to(cursor_x - self.size // 2, cursor_y - self.size // 2)

    def show(self, visible):
        user32.ShowWindow(self.hwnd, SW_SHOWNOACTIVATE if visible else SW_HIDE)

    def bring_to_top(self):
        user32.SetWindowPos(
            self.hwnd, wintypes.HWND(HWND_TOPMOST), 0, 0, 0, 0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        )

    def post(self, msg):
        user32.PostMessageW(self.hwnd, msg, 0, 0)

    def post_exit(self):
        self.post(WM_APP_EXIT)

    def destroy(self):
        try:
            _windows_by_hwnd.pop(int(self.hwnd), None)
            if self._session_notify:
                wtsapi32.WTSUnRegisterSessionNotification(self.hwnd)
                self._session_notify = False
            if self._power_notify:
                user32.UnregisterPowerSettingNotification(self._power_notify)
                self._power_notify = None
            if self._dib is not None:
                _free_dib(self._dib)
                self._dib = None
            user32.DestroyWindow(self.hwnd)
        except Exception:
            pass


# mouse-circle engine (runs in its own thread)
class MouseCircle:
    """Owns every layered window and all render state. Runs on its own thread;
    other threads only flip flags (enabled, request_settings_reload, post_exit)
    and post WM_APP_WAKE so a sleeping loop sees them."""

    def __init__(self):
        self.running = True
        self.enabled = CIRCLE_ENABLED
        self.visible = True  # session state
        # Called on the mouse-circle thread with a short reason after a
        # display event (mode change, monitor on, resume, unlock, device
        # change); any of them can reset gamma ramps.
        self.on_display_change = None
        self.cursor_window = None
        self.ripples = []
        self._ripple_pool = []
        self._ready = threading.Event()
        self._settings_pending = False
        self._cursor_tile_cache = {}
        self._ripple_frame_cache = {}
        self._ripple_cache_bytes = 0
        self._prewarm = None
        self._max_build_s = 0.0
        self._last_pos = None
        self._last_color = None
        self._cursor_drawn = False
        self._cursor_shown = False
        self._raw_input_on = False
        self._raw_input_failed = False

    def _wake(self):
        w = self.cursor_window
        if w is not None:
            w.post(WM_APP_WAKE)

    def request_settings_reload(self):
        self._settings_pending = True
        self._wake()

    def set_enabled(self, value):
        self.enabled = bool(value)
        self._wake()

    def _cursor_wanted(self):
        return self.enabled and self.visible and RING_ENABLED

    def _on_session_change(self, code):
        if code == WTS_SESSION_LOCK:
            self.visible = False
        elif code == WTS_SESSION_UNLOCK:
            self.visible = True
            # The color calibration loader runs at unlock and can reset ramps.
            self._on_display_change("unlock")

    def _clear_caches(self):
        self._cursor_tile_cache.clear()
        self._ripple_frame_cache.clear()
        self._ripple_cache_bytes = 0
        self._cursor_drawn = False
        self._last_pos = None
        self._last_color = None

    def _apply_settings(self):
        self._settings_pending = False
        try:
            resized = load_circle_settings()
        except ValueError as e:
            sys.stderr.write(f"invalid circle setting: {e}\n")
            return
        if resized:
            try:
                self._recreate_cursor_window()
            except Exception as e:
                sys.stderr.write(f"reconfigure failed: {e}\n")
        self._clear_caches()
        self._prewarm = self._prewarm_jobs()

    def _recreate_cursor_window(self):
        # Raw input is registered to the old window; drop it first.
        self._set_raw_input(False)
        old = self.cursor_window
        self.cursor_window = LayeredWindow(
            CURSOR_WINDOW_SIZE, session_notify=True, visible=self._cursor_wanted())
        self.cursor_window.on_session_change = self._on_session_change
        self.cursor_window.on_display_change = self._on_display_change
        self._cursor_shown = self._cursor_wanted()
        self.cursor_window.bring_to_top()
        old.destroy()

    def _on_display_change(self, reason):
        if self.on_display_change:
            self.on_display_change(reason)

    # idle wait
    def _set_raw_input(self, on):
        """Turns the background raw-mouse-input sink on or off. Returns True
        when it is on, so the loop may sleep until the mouse moves. It stays
        off while the ring is being drawn, so a 1000 Hz mouse doesn't flood
        the thread with WM_INPUT messages."""
        if on == self._raw_input_on:
            return on
        if on and self._raw_input_failed:
            return False
        rid = RAWINPUTDEVICE(
            0x01, 0x02,  # generic desktop page, mouse
            RIDEV_INPUTSINK if on else RIDEV_REMOVE,
            self.cursor_window.hwnd if on else None,
        )
        if user32.RegisterRawInputDevices(byref(rid), 1, ctypes.sizeof(rid)):
            self._raw_input_on = on
        elif on:
            # Fall back to polling at TARGET_FPS, as before.
            self._raw_input_failed = True
            sys.stderr.write(f"raw input unavailable: {ctypes.WinError()}\n")
        else:
            self._raw_input_on = False
        return self._raw_input_on

    @staticmethod
    def _wait(timeout_s=None):
        """Sleep until a message (raw input, wake, session, display) arrives
        or timeout_s passes; None waits for a message only."""
        ms = INFINITE if timeout_s is None else max(0, int(timeout_s * 1000))
        user32.MsgWaitForMultipleObjectsEx(0, None, ms, QS_ALLINPUT, MWMO_INPUTAVAILABLE)

    # ripple windows
    def _acquire_ripple_window(self):
        if self._ripple_pool:
            return self._ripple_pool.pop()
        return LayeredWindow(1, visible=False, own_dib=False)

    def _release_ripple_window(self, w):
        if len(self._ripple_pool) < RIPPLE_POOL_MAX:
            w.show(False)
            self._ripple_pool.append(w)
        else:
            w.destroy()

    def _release_all_ripples(self):
        for r in self.ripples:
            self._release_ripple_window(r["window"])
        self.ripples = []

    def _spawn_ripple(self, x, y, color):
        if not RIPPLE_ENABLED:
            return
        try:
            w = self._acquire_ripple_window()
        except Exception as e:
            sys.stderr.write(f"ripple window failed: {e}\n")
            return
        r = {"start": time.monotonic(), "color": color,
             "x": x, "y": y, "window": w, "last_frame": 0}
        self._show_ripple_frame(r, 0, _ripple_frame_count())
        w.show(True)
        w.bring_to_top()
        self.ripples.append(r)

    def _poll_buttons(self, x, y):
        pressed_color = None
        for vk, color in (
            (win32con.VK_LBUTTON, _LEFT_RGB),
            (win32con.VK_RBUTTON, _RIGHT_RGB),
            (win32con.VK_MBUTTON, _MIDDLE_RGB),
        ):
            try:
                s = win32api.GetKeyState(vk)
            except Exception:
                s = 0
            if s < 0 and self.state[vk] >= 0:
                self._spawn_ripple(x, y, color)
                if self.cursor_window is not None:
                    self.cursor_window.bring_to_top()
                pressed_color = color
            self.state[vk] = s
            if s < 0 and pressed_color is None:
                pressed_color = color
        return pressed_color

    # tile building + caches
    def _build_cursor_bytes(self, color):
        size = self.cursor_window.size
        center = size // 2
        img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
        halo_rgb = (tuple(int(c * HALO_COLOR_SCALE) for c in color)
                    if HALO_ENABLED else None)
        aa_ring(
            img, center, center, CURSOR_RADIUS, RING_THICKNESS, color,
            _RING_ALPHA_CENTER_U8, _RING_ALPHA_EDGE_U8,
            halo_rgb=halo_rgb,
            halo_thickness=RING_THICKNESS * HALO_THICKNESS_FACTOR,
            halo_alpha_inner=_HALO_ALPHA_INNER_U8,
            halo_alpha_outer=_HALO_ALPHA_OUTER_U8,
        )
        return premultiply_bgra(img)

    def _cursor_bytes(self, color):
        cached = self._cursor_tile_cache.get(color)
        if cached is None:
            cached = self._build_cursor_bytes(color)
            self._cursor_tile_cache[color] = cached
        return cached

    def _build_ripple_frame(self, color, frame_idx, frame_count):
        """(size, bytes): the frame cropped to its ring, not the full
        RIPPLE_WINDOW_SIZE square, since the ring is small for most of the
        animation. Cuts the default cache from ~43 MB to ~5 MB."""
        radius, fade = _ripple_progress(frame_idx, frame_count)
        size = _ripple_frame_size(radius)
        center = size // 2
        img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
        halo_rgb = (tuple(int(c * HALO_COLOR_SCALE) for c in color)
                    if HALO_ENABLED else None)
        aa_ring(
            img, center, center, radius, RIPPLE_THICKNESS, color,
            int(_RING_ALPHA_CENTER_U8 * fade), int(_RING_ALPHA_EDGE_U8 * fade),
            halo_rgb=halo_rgb,
            halo_thickness=RIPPLE_THICKNESS * HALO_THICKNESS_FACTOR,
            halo_alpha_inner=int(_HALO_ALPHA_INNER_U8 * fade),
            halo_alpha_outer=int(_HALO_ALPHA_OUTER_U8 * fade),
        )
        return size, premultiply_bgra(img)

    def _ripple_frame(self, color, frame_idx, frame_count):
        # frame_count is fixed between settings reloads, which clear the cache.
        key = (color, frame_idx)
        f = self._ripple_frame_cache.get(key)
        if f is None:
            f = self._build_ripple_frame(color, frame_idx, frame_count)
            n = len(f[1])
            if self._ripple_cache_bytes + n <= RIPPLE_CACHE_BUDGET:
                self._ripple_frame_cache[key] = f
                self._ripple_cache_bytes += n
        return f

    def cache_bytes(self):
        """Bytes held by cached cursor tiles and ripple frames."""
        return (self._ripple_cache_bytes
                + sum(len(b) for b in self._cursor_tile_cache.values()))

    def _prewarm_jobs(self):
        for color in (_IDLE_RGB, _LEFT_RGB, _RIGHT_RGB, _MIDDLE_RGB):
            yield lambda color=color: self._cursor_bytes(color)
        if not RIPPLE_ENABLED:
            return
        frame_count = _ripple_frame_count()
        for color in (_LEFT_RGB, _RIGHT_RGB, _MIDDLE_RGB):
            for i in range(frame_count):
                size = _ripple_frame_size(_ripple_progress(i, frame_count)[0])
                if self._ripple_cache_bytes + size * size * 4 > RIPPLE_CACHE_BUDGET:
                    return
                yield lambda color=color, i=i: self._ripple_frame(
                    color, i, frame_count)

    def _run_prewarm(self, deadline):
        """Build cached tiles while the time left before deadline exceeds the
        slowest build seen so far."""
        while self._prewarm is not None:
            start = time.monotonic()
            if deadline - start <= self._max_build_s:
                return
            job = next(self._prewarm, None)
            if job is None:
                self._prewarm = None
                return
            job()
            self._max_build_s = max(self._max_build_s, time.monotonic() - start)

    # per-frame rendering
    def _show_ripple_frame(self, r, frame_idx, frame_count):
        size, b = self._ripple_frame(r["color"], frame_idx, frame_count)
        center = size // 2
        r["window"].update_at(r["x"] - center, r["y"] - center, b, size)

    def _render_ripples(self):
        now = time.monotonic()
        frame_count = _ripple_frame_count()
        alive = []
        for r in self.ripples:
            t = (now - r["start"]) / RIPPLE_DURATION
            if t >= 1.0:
                self._release_ripple_window(r["window"])
                continue
            alive.append(r)
            frame_idx = min(int(t * frame_count), frame_count - 1)
            if frame_idx == r["last_frame"]:
                continue
            r["last_frame"] = frame_idx
            self._show_ripple_frame(r, frame_idx, frame_count)
        self.ripples = alive

    def _render(self):
        """Draws one frame. Returns True while anything is happening (the
        cursor moved, a button is held, a ripple is playing), which keeps the
        loop polling at TARGET_FPS."""
        try:
            x, y = win32api.GetCursorPos()
        except Exception:
            return False
        pressed = self._poll_buttons(x, y)
        moved = (x, y) != self._last_pos
        if RING_ENABLED:
            color = pressed or _IDLE_RGB
            if not self._cursor_drawn or color != self._last_color:
                self.cursor_window.update_at_cursor(x, y, self._cursor_bytes(color))
                self._cursor_drawn = True
            elif moved:
                self.cursor_window.move_to_cursor(x, y)
            self._last_color = color
        self._last_pos = (x, y)
        self._render_ripples()
        return moved or pressed is not None or bool(self.ripples)

    def post_exit(self):
        self.running = False
        if self.cursor_window is not None:
            self.cursor_window.post_exit()

    def _pump(self, msg):
        while user32.PeekMessageW(byref(msg), None, 0, 0, PM_REMOVE):
            if msg.message == WM_QUIT:
                self.running = False
                return
            user32.TranslateMessage(byref(msg))
            user32.DispatchMessageW(byref(msg))

    def run(self):
        try:
            self._run()
        finally:
            try:
                self._set_raw_input(False)
            except Exception:
                pass
            self._release_all_ripples()
            for w in self._ripple_pool:
                w.destroy()
            self._ripple_pool = []
            if self.cursor_window is not None:
                self.cursor_window.destroy()
            _free_scratch_dibs()

    def _run(self):
        self.cursor_window = LayeredWindow(CURSOR_WINDOW_SIZE, session_notify=True)
        self.cursor_window.on_session_change = self._on_session_change
        self.cursor_window.on_display_change = self._on_display_change
        self._cursor_shown = True
        self.state = {
            win32con.VK_LBUTTON: win32api.GetKeyState(win32con.VK_LBUTTON),
            win32con.VK_RBUTTON: win32api.GetKeyState(win32con.VK_RBUTTON),
            win32con.VK_MBUTTON: win32api.GetKeyState(win32con.VK_MBUTTON),
        }
        self._prewarm = self._prewarm_jobs()
        self._ready.set()

        msg = MSG()
        next_tick = time.monotonic()
        next_topmost = next_tick + TOPMOST_REASSERT_INTERVAL
        last_active = next_tick
        while self.running:
            self._pump(msg)
            if not self.running:
                break
            if self._settings_pending:
                self._apply_settings()
                last_active = time.monotonic()
            desired_cursor_shown = self._cursor_wanted()
            if desired_cursor_shown != self._cursor_shown:
                self.cursor_window.show(desired_cursor_shown)
                self._cursor_shown = desired_cursor_shown
                if not desired_cursor_shown:
                    self._cursor_drawn = False

            if not (self.enabled and self.visible):
                # Off or locked: nothing to draw, so sleep until a message
                # (enable, unlock, settings, exit) instead of ticking.
                if self.ripples:
                    self._release_all_ripples()
                self._set_raw_input(False)
                self._wait()
                next_tick = last_active = time.monotonic()
                continue

            try:
                if self._render():
                    last_active = time.monotonic()
            except Exception as e:
                sys.stderr.write(f"render error: {e}\n")
                time.sleep(0.5)
            now = time.monotonic()
            if self._prewarm is not None:
                last_active = now
            if now >= next_topmost:
                if desired_cursor_shown:
                    self.cursor_window.bring_to_top()
                next_topmost = now + TOPMOST_REASSERT_INTERVAL

            if now - last_active >= IDLE_AFTER and self._set_raw_input(True):
                # Idle: sleep until the mouse reports input, a message comes
                # in, the slow fallback poll, or the next topmost reassert.
                self._wait(min(IDLE_POLL_INTERVAL, max(0.0, next_topmost - now)))
                next_tick = time.monotonic()
                continue
            self._set_raw_input(False)

            next_tick += 1 / TARGET_FPS
            self._run_prewarm(next_tick)
            sleep = next_tick - time.monotonic()
            if sleep > 0:
                time.sleep(sleep)
            else:
                next_tick = time.monotonic()


# dimmer
def _desktop_display_names():
    names = []
    dd = DISPLAY_DEVICEW()
    dd.cb = ctypes.sizeof(dd)
    i = 0
    while user32.EnumDisplayDevicesW(None, i, byref(dd), 0):
        if dd.StateFlags & DISPLAY_DEVICE_ATTACHED_TO_DESKTOP:
            names.append(dd.DeviceName)
        i += 1
    return names


def _gamma_ramp(s, nudge=False):
    ramp = (wintypes.WORD * 768)()
    for i in range(256):
        ramp[i] = ramp[256 + i] = ramp[512 + i] = min(65535, round(i * 257 * s))
    if nudge:
        # One step off at the top entry: invisible, but a different ramp, so
        # the driver can't skip it as unchanged.
        for c in (255, 511, 767):
            ramp[c] = ramp[c] - 1 if ramp[c] else 1
    return ramp


def gamma_set_scale(s, force=False):
    """Scales every display's hardware gamma ramp by s; False if any display
    refused it.

    The ramp is applied at scan-out, after composition, so the dim covers the
    cursor too and leaves fullscreen flip and VRR alone. The Magnification
    API's full-screen color effect, which spares the cursor, keeps G-SYNC from
    engaging. Windows refuses ramps this far from identity unless
    HKLM\\SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\ICM has
    GdiIcmGammaRange = 256.

    force first sets a ramp one step away, so a display whose hardware lost
    the ramp (monitor sleep, a DisplayPort relink) gets it again even if
    Windows still reports the old ramp and would skip an identical one."""
    s = max(0.0, min(1.0, s))
    ramp = _gamma_ramp(s)
    nudged = _gamma_ramp(s, nudge=True) if force else None
    ok = True
    for name in _desktop_display_names():
        hdc = gdi32.CreateDCW(name, None, None, None)
        if not hdc:
            ok = False
            continue
        if nudged is not None:
            gdi32.SetDeviceGammaRamp(hdc, byref(nudged))
        ok = bool(gdi32.SetDeviceGammaRamp(hdc, byref(ramp))) and ok
        gdi32.DeleteDC(hdc)
    return ok


# Entries sampled when reading a ramp back, and how far (out of 65535) an
# entry may sit from the expected value; drivers can round to 10 bits.
_GAMMA_SAMPLES = (32, 64, 128, 192, 255)
_GAMMA_TOLERANCE = 1024


def _ramp_near(ramp, s):
    return all(
        abs(ramp[c * 256 + i] - min(65535, round(i * 257 * s))) <= _GAMMA_TOLERANCE
        for c in range(3) for i in _GAMMA_SAMPLES)


def gamma_reset_displays(s):
    """Names of displays whose ramp reads back as identity although s calls
    for a dim, i.e. something reset it (driver, monitor wake, calibration
    loader). A ramp some other program set on purpose (a game's brightness,
    Night light, a calibration curve) is neither identity nor ours, and is
    left alone rather than fought over."""
    if s > 0.97:
        return []
    reset = []
    ramp = (wintypes.WORD * 768)()
    for name in _desktop_display_names():
        hdc = gdi32.CreateDCW(name, None, None, None)
        if not hdc:
            continue
        ok = gdi32.GetDeviceGammaRamp(hdc, byref(ramp))
        gdi32.DeleteDC(hdc)
        if ok and _ramp_near(ramp, 1.0) and not _ramp_near(ramp, s):
            reset.append(name)
    return reset


def read_gamma_range():
    """GdiIcmGammaRange from the 64-bit registry view, or None if unset."""
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, ICM_KEY, 0,
                            winreg.KEY_READ | winreg.KEY_WOW64_64KEY) as k:
            value, kind = winreg.QueryValueEx(k, GAMMA_RANGE_VALUE)
    except OSError:
        return None
    return value if kind == winreg.REG_DWORD else None


def write_gamma_range_elevated():
    """Sets GdiIcmGammaRange = 256 with reg.exe, run as administrator, so
    Windows shows its UAC prompt. Blocks until reg.exe ends. Returns True on
    success, False if it failed, None if the prompt was declined."""
    import pywintypes
    import win32event
    import win32process
    from win32com.shell import shell, shellcon
    reg = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "reg.exe")
    params = (f'add "HKLM\\{ICM_KEY}" /v {GAMMA_RANGE_VALUE} /t REG_DWORD '
              f'/d {GAMMA_RANGE_WANTED} /f /reg:64')
    try:
        info = shell.ShellExecuteEx(
            fMask=shellcon.SEE_MASK_NOCLOSEPROCESS, lpVerb="runas",
            lpFile=reg, lpParameters=params, nShow=win32con.SW_HIDE)
    except pywintypes.error as e:
        if e.winerror == 1223:  # ERROR_CANCELLED: UAC prompt declined
            return None
        sys.stderr.write(f"reg.exe failed to start: {e}\n")
        return False
    h = info["hProcess"]
    try:
        win32event.WaitForSingleObject(h, 30000)
        code = win32process.GetExitCodeProcess(h)
    finally:
        win32api.CloseHandle(h)
    if code != 0:
        sys.stderr.write(f"reg.exe exited with {code}\n")
    return code == 0 and read_gamma_range() == GAMMA_RANGE_WANTED


class App:
    def __init__(self):
        self.level = 0
        self.last_nonzero = INITIAL_NONZERO if INITIAL_NONZERO > 0 else 40
        self._anim_job = None
        self._current = 0.0
        self._save_job = None
        self._settings_win = None
        self._gamma_refused = False
        self._gamma_refused_noted = False
        self._gamma_offer_busy = False
        self._reapply_jobs = []
        self._startup_job = None
        self._startup_level = 0

        self.root = tk.Tk()
        self.root.withdraw()

        # Clears a ramp left dimmed by a previous run that ended without quitting.
        gamma_set_scale(1.0)

        self.mouse = MouseCircle()
        self.mouse.on_display_change = self._on_display_event_threadsafe
        self.mouse_thread = threading.Thread(target=self.mouse.run, daemon=True)
        self.mouse_thread.start()
        self.mouse._ready.wait(timeout=5)
        self.mouse.set_enabled(CIRCLE_ENABLED)

        def level_item(p):
            def on_click(_icon, _item):
                self.root.after(0, lambda: self._set(p))

            def is_checked(_item):
                return self.level == p

            if p == 0:
                label = "0% (off)"
            elif p == max(LEVELS):
                label = f"{p}% (darkest)"
            else:
                label = f"{p}%"
            return pystray.MenuItem(label, on_click, checked=is_checked, radio=True)

        def on_toggle(_icon, _item):
            self.root.after(0, self._toggle)

        def on_mouse_circle(_icon, _item):
            self.root.after(0, self._toggle_mouse_circle)

        def mouse_checked(_item):
            return self.mouse.enabled

        def on_deeper(_icon, _item):
            self.root.after(0, self._offer_gamma_range)

        def deeper_visible(_item):
            return read_gamma_range() != GAMMA_RANGE_WANTED

        self.tray = pystray.Icon(
            "mousecircledim",
            make_tray_icon(),
            "MouseCircleDim",
            menu=pystray.Menu(
                pystray.MenuItem("Toggle dim", on_toggle, default=True, visible=False),
                *(level_item(p) for p in LEVELS),
                pystray.Menu.SEPARATOR,
                pystray.MenuItem("Mouse circle", on_mouse_circle, checked=mouse_checked),
                pystray.MenuItem("Edit settings…", self._open_settings),
                pystray.MenuItem("Allow deeper dimming…", on_deeper, visible=deeper_visible),
                pystray.Menu.SEPARATOR,
                pystray.MenuItem("Quit", self._tray_quit),
            ),
        )
        threading.Thread(target=self.tray.run, kwargs={"setup": self._tray_ready},
                         daemon=True).start()

        if INITIAL_LEVEL > 0:
            if STARTUP_DELAY > 0:
                # A level set too dark could leave the screen unreadable from
                # the first frame, so wait and say how to cancel.
                self._startup_level = INITIAL_LEVEL
                self._startup_job = self.root.after(
                    STARTUP_DELAY * 1000, self._finish_startup)
            else:
                self.root.after(0, lambda: self._set(INITIAL_LEVEL))
        self._update_title()
        self.root.after(GAMMA_WATCH_MS, self._gamma_watch)

    # tray
    def _tray_ready(self, icon):
        icon.visible = True
        if self._startup_job is not None:
            self._notify(
                f"Dimming to {self._startup_level}% in {STARTUP_DELAY} s. "
                "Click the tray icon to stay undimmed.")

    def _notify(self, text):
        try:
            self.tray.notify(text, "MouseCircleDim")
        except Exception:
            pass

    def _update_title(self):
        if self._startup_job is not None:
            state = f"dimming to {self._startup_level}% shortly"
        elif self.level:
            state = f"dim {self.level}%"
        else:
            state = "not dimmed"
        try:
            self.tray.title = f"MouseCircleDim · {state}"
        except Exception:
            pass

    def _refresh_tray(self):
        self._update_title()
        try:
            self.tray.update_menu()
        except Exception:
            pass

    # startup delay
    def _finish_startup(self):
        self._startup_job = None
        self._set(self._startup_level)

    def _cancel_startup(self):
        if self._startup_job is None:
            return False
        try:
            self.root.after_cancel(self._startup_job)
        except Exception:
            pass
        self._startup_job = None
        return True

    # gamma
    def _apply(self, a, force=False):
        self._current = a
        if gamma_set_scale(1.0 - a, force=force):
            self._gamma_refused = False
            return
        self._gamma_refused = True
        if self._gamma_refused_noted:
            return
        self._gamma_refused_noted = True
        # Out of the animation tick that found it; the offer may open a dialog.
        self.root.after(0, lambda: self._offer_gamma_range(after_refusal=True))

    def _on_display_event_threadsafe(self, reason):
        # Called on the mouse-circle thread.
        try:
            self.root.after(0, lambda: self._on_display_event(reason))
        except Exception:
            pass

    def _on_display_event(self, reason):
        """Reapply the ramp now and a few times over the next seconds, since
        drivers can reset it after the event that told us about it."""
        for job in self._reapply_jobs:
            try:
                self.root.after_cancel(job)
            except Exception:
                pass
        self._reapply_jobs = []
        if self._current <= 0:
            return
        sys.stderr.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} reapplying gamma: {reason}\n")
        for delay in GAMMA_REAPPLY_OFFSETS_MS:
            self._reapply_jobs.append(self.root.after(delay, self._reapply))

    def _reapply(self):
        if self._anim_job is None and self._current > 0:
            self._apply(self._current, force=True)

    def _gamma_watch(self):
        """Catches a reset that came without any event we listen for."""
        try:
            if (self._current > 0 and self._anim_job is None
                    and not self._gamma_refused):
                reset = gamma_reset_displays(1.0 - self._current)
                if reset:
                    sys.stderr.write(
                        f"{time.strftime('%Y-%m-%d %H:%M:%S')} gamma was reset on "
                        f"{', '.join(reset)}; reapplying\n")
                    self._apply(self._current, force=True)
        except Exception as e:
            sys.stderr.write(f"gamma watch failed: {e}\n")
        self.root.after(GAMMA_WATCH_MS, self._gamma_watch)

    def _ask(self, title, text):
        """Yes/no dialog that comes up in front, though the root is hidden."""
        top = tk.Toplevel(self.root)
        top.withdraw()
        top.attributes("-topmost", True)
        try:
            return messagebox.askyesno(title, text, parent=top)
        finally:
            top.destroy()

    def _offer_gamma_range(self, after_refusal=False):
        """Offers to set GdiIcmGammaRange, which Windows needs before it
        accepts ramps dark enough for the deeper levels. Writes nothing
        unless the user says yes here and again at Windows' UAC prompt."""
        if self._gamma_offer_busy:
            return
        current = read_gamma_range()
        if current == GAMMA_RANGE_WANTED:
            if after_refusal:
                self._notify(
                    "Windows refused this dim level although deeper dimming is "
                    "allowed. Sign out of Windows and back in if you allowed it recently.")
            else:
                self._notify("Deeper dimming is already allowed.")
            return
        lead = ("Windows refused to dim this far. " if after_refusal else "")
        if not self._ask(
                "Allow deeper dimming?",
                lead + "Windows limits how dark a display's gamma ramp may go "
                "(about 50% dim). "
                f"MouseCircleDim can set {GAMMA_RANGE_VALUE} = {GAMMA_RANGE_WANTED} "
                f"under HKLM\\{ICM_KEY} to lift that limit.\n\n"
                "It's a one-time change. Windows will ask for administrator "
                "permission, and it takes effect after you sign out and back "
                "in.\n\nSet it now?"):
            return
        self._gamma_offer_busy = True

        def work():
            try:
                result = write_gamma_range_elevated()
            except Exception as e:
                sys.stderr.write(f"setting {GAMMA_RANGE_VALUE} failed: {e}\n")
                result = False
            try:
                self.root.after(0, lambda: self._gamma_range_done(result))
            except Exception:
                pass

        threading.Thread(target=work, daemon=True).start()

    def _gamma_range_done(self, result):
        self._gamma_offer_busy = False
        self._refresh_tray()
        if result is None:
            return  # UAC prompt declined
        if not result:
            self._notify(f"Couldn't set {GAMMA_RANGE_VALUE}. Nothing was changed.")
            return
        if self._current <= 0 or gamma_set_scale(1.0 - self._current):
            self._gamma_refused = False
            self._notify("Deeper dimming is allowed now.")
        else:
            self._notify("Deeper dimming is allowed. Sign out of Windows and back in to finish.")
        if self._settings_win is not None and self._settings_win.winfo_exists():
            self._settings_win.event_generate("<<GammaRangeChanged>>")

    # levels
    def _set(self, p):
        self._cancel_startup()
        self.level = p
        if p > 0:
            self.last_nonzero = p
        self._animate_to(p / 100.0, duration_ms=500)
        _cfg["dim"]["LAST_LEVEL"] = str(p)
        _cfg["dim"]["LAST_NONZERO"] = str(self.last_nonzero)
        self._schedule_save()
        self._refresh_tray()

    def _schedule_save(self, delay_ms=3000):
        if self._save_job is not None:
            try:
                self.root.after_cancel(self._save_job)
            except Exception:
                pass
        self._save_job = self.root.after(delay_ms, self._do_save)

    def _do_save(self):
        self._save_job = None
        _save_ini()

    def _flush_save(self):
        if self._save_job is not None:
            try:
                self.root.after_cancel(self._save_job)
            except Exception:
                pass
            self._save_job = None
            _save_ini()

    def _animate_to(self, target, duration_ms=500, step_ms=16):
        if self._anim_job is not None:
            try:
                self.root.after_cancel(self._anim_job)
            except Exception:
                pass
            self._anim_job = None

        start = self._current
        delta = target - start
        if abs(delta) < 1e-4 or duration_ms <= 0:
            self._apply(target)
            return

        steps = max(1, duration_ms // step_ms)
        i = {"n": 0}

        def ease(t):
            return 3 * t * t - 2 * t * t * t

        def tick():
            i["n"] += 1
            t = min(1.0, i["n"] / steps)
            self._apply(start + delta * ease(t))
            if t < 1.0:
                self._anim_job = self.root.after(step_ms, tick)
            else:
                self._anim_job = None

        self._anim_job = self.root.after(step_ms, tick)

    def _toggle(self):
        if self._startup_job is not None:
            # Clicked while the startup dim is pending: stay undimmed.
            self._set(0)
            return
        self._set(0 if self.level > 0 else self.last_nonzero)

    def _toggle_mouse_circle(self):
        self.mouse.set_enabled(not self.mouse.enabled)
        _cfg["circle"]["ENABLED"] = "true" if self.mouse.enabled else "false"
        self._schedule_save()
        self._refresh_tray()

    def _open_settings(self, _icon=None, _item=None):
        self.root.after(0, self._show_settings_window)

    def _show_settings_window(self):
        if self._settings_win is not None and self._settings_win.winfo_exists():
            self._settings_win.deiconify()
            self._settings_win.lift()
            self._settings_win.focus_force()
            return

        win = tk.Toplevel(self.root)
        self._settings_win = win
        win.title("MouseCircleDim settings")
        win.resizable(False, False)
        try:
            icon_photo = ImageTk.PhotoImage(make_tray_icon(32), master=win)
            win.iconphoto(True, icon_photo)
            win._icon_ref = icon_photo  # prevent GC
        except Exception:
            pass

        def bind_wheel(spin):
            def on_wheel(e):
                spin.invoke("buttonup" if e.delta > 0 else "buttondown")
                return "break"
            spin.bind("<MouseWheel>", on_wheel)

        FMT = {"int": "%.0f", "f1": "%.1f", "f2": "%.2f"}

        def make_spin(parent, kind, lo, hi, step, initial, build_edit):
            """build_edit(var) -> on_edit callable. Ensures closure captures
            this iteration's var, not the loop's trailing binding. The var
            trace fires for typing, arrow clicks, and the wheel."""
            fmt = FMT[kind]
            var = tk.StringVar(value=fmt % float(initial))
            on_edit = build_edit(var)
            sp = tk.Spinbox(
                parent, from_=lo, to=hi, increment=step, format=fmt,
                textvariable=var, width=7, justify="right",
            )
            var.trace_add("write", lambda *_: on_edit())
            bind_wheel(sp)
            return sp, var

        frame = tk.Frame(win, padx=12, pady=12)
        frame.pack(fill="both", expand=True)

        section = "circle"
        reset_actions = []
        batch = {"active": False}

        def apply_changes():
            self._schedule_save()
            self.mouse.request_settings_reload()

        def commit(key, value):
            _cfg[section][key] = value
            if not batch["active"]:
                apply_changes()

        heading_font = tkfont.nametofont("TkDefaultFont").copy()
        heading_font.configure(weight="bold")
        win._heading_font = heading_font  # keep alive with the window

        def reset_all():
            batch["active"] = True
            try:
                for a in reset_actions:
                    a()
            finally:
                batch["active"] = False
            apply_changes()

        tk.Label(frame, text="Mouse circle", font=heading_font,
                 anchor="w").grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 4))
        for row, (key, label, kind, lo, hi, step) in enumerate(CIRCLE_FIELDS, start=1):
            tk.Label(frame, text=label, anchor="w").grid(
                row=row, column=0, sticky="w", padx=(0, 10), pady=2)

            if kind == "bool":
                var = tk.BooleanVar(value=_cfg[section].getboolean(key))
                var.trace_add(
                    "write",
                    lambda *_, key=key, var=var: commit(
                        key, "true" if var.get() else "false"))
                tk.Checkbutton(frame, variable=var).grid(
                    row=row, column=1, sticky="w", pady=2)
                default_str = _DEFAULTS[section][key]
                reset_actions.append(
                    lambda v=var, d=default_str: v.set(d.lower() == "true"))

            elif kind == "color":
                vals = [float(x.strip()) for x in _cfg[section][key].split(",")]
                vals = (vals + [0.0, 0.0, 0.0])[:3]
                holder = tk.Frame(frame)
                holder.grid(row=row, column=1, sticky="w", pady=2)
                stringvars = []
                def color_on_edit(key=key, svs=stringvars):
                    try:
                        parts = ["%.2f" % float(sv.get()) for sv in svs]
                    except ValueError:
                        return
                    commit(key, ", ".join(parts))
                def build_color_edit(_var):
                    return color_on_edit
                for i, v in enumerate(vals):
                    sp, sv = make_spin(holder, kind="f2", lo=lo, hi=hi, step=step,
                                       initial=v, build_edit=build_color_edit)
                    sp.pack(side="left", padx=(0 if i == 0 else 4, 0))
                    stringvars.append(sv)
                default_parts = [float(x.strip())
                                 for x in _DEFAULTS[section][key].split(",")]
                def reset_color(svs=stringvars, parts=default_parts):
                    for sv, p in zip(svs, parts):
                        sv.set("%.2f" % p)
                reset_actions.append(reset_color)

            else:
                initial = float(_cfg[section][key])
                fmt = FMT[kind]
                def build_edit(var, key=key, fmt=fmt):
                    def on_edit():
                        try:
                            commit(key, fmt % float(var.get()))
                        except ValueError:
                            return
                    return on_edit
                sp, var = make_spin(frame, kind, lo, hi, step, initial, build_edit)
                sp.grid(row=row, column=1, sticky="w", pady=2)
                default_str = _DEFAULTS[section][key]
                reset_actions.append(
                    lambda v=var, fmt=fmt, d=default_str: v.set(fmt % float(d)))

        # Dimming
        row = len(CIRCLE_FIELDS) + 1
        tk.Label(frame, text="Dimming", font=heading_font,
                 anchor="w").grid(row=row, column=0, columnspan=2, sticky="w", pady=(10, 4))
        row += 1
        tk.Label(frame, text="Startup delay (s)", anchor="w").grid(
            row=row, column=0, sticky="w", padx=(0, 10), pady=2)

        def build_delay_edit(var):
            def on_edit():
                global STARTUP_DELAY
                try:
                    v = _clamp(int(float(var.get())), 0, STARTUP_DELAY_MAX)
                except ValueError:
                    return
                STARTUP_DELAY = v
                _cfg["dim"]["STARTUP_DELAY"] = str(v)
                self._schedule_save()
            return on_edit
        sp, delay_var = make_spin(frame, "int", 0, STARTUP_DELAY_MAX, 1,
                                  STARTUP_DELAY, build_delay_edit)
        sp.grid(row=row, column=1, sticky="w", pady=2)
        reset_actions.append(lambda v=delay_var: v.set(_DEFAULTS["dim"]["STARTUP_DELAY"]))
        row += 1

        tk.Label(frame, text="Deeper dimming", anchor="w").grid(
            row=row, column=0, sticky="w", padx=(0, 10), pady=2)
        deeper = tk.Frame(frame)
        deeper.grid(row=row, column=1, sticky="w", pady=2)
        deeper_label = tk.Label(deeper, anchor="w")
        deeper_label.pack(side="left")
        deeper_btn = tk.Button(deeper, text="Allow…", command=self._offer_gamma_range)

        def refresh_deeper(_e=None):
            if read_gamma_range() == GAMMA_RANGE_WANTED:
                deeper_label.config(text="Allowed")
                deeper_btn.pack_forget()
            else:
                deeper_label.config(text="Limited by Windows")
                deeper_btn.pack(side="left", padx=(8, 0))
        refresh_deeper()
        win.bind("<<GammaRangeChanged>>", refresh_deeper)
        row += 1

        btns = tk.Frame(frame)
        btns.grid(row=row, column=0, columnspan=2, sticky="ew", pady=(12, 0))
        tk.Button(btns, text="Defaults", command=reset_all).pack(side="left", padx=4)
        tk.Button(btns, text="Close", command=lambda: on_close()).pack(side="right", padx=4)

        def on_close():
            self._flush_save()
            win.destroy()
            self._settings_win = None

        win.protocol("WM_DELETE_WINDOW", on_close)
        win.bind("<Escape>", lambda _e: on_close())
        # Opened from the tray, the window would otherwise come up behind
        # whatever has focus.
        win.lift()
        win.attributes("-topmost", True)
        win.after(200, lambda: win.winfo_exists() and win.attributes("-topmost", False))
        win.focus_force()

    def _tray_quit(self, _icon, _item):
        self.root.after(0, self.quit)

    def quit(self):
        self._cancel_startup()
        try:
            self._flush_save()
        except Exception:
            pass
        try:
            self.mouse.post_exit()
            # Let it destroy its windows and DIBs before the process ends.
            self.mouse_thread.join(timeout=1.0)
        except Exception:
            pass
        try:
            gamma_set_scale(1.0)
        except Exception:
            pass
        try:
            self.tray.stop()
        except Exception:
            pass
        try:
            self.root.destroy()
        except tk.TclError:
            pass

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    try:
        App().run()
    finally:
        # Also after a crash in the main thread: don't leave the screen dimmed.
        try:
            gamma_set_scale(1.0)
        except Exception:
            pass
