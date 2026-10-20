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

# real imports
import configparser
import ctypes
import subprocess
import threading
import time
import tkinter as tk
from ctypes import (
    POINTER, Structure, WINFUNCTYPE, byref, c_int, c_ubyte, c_void_p, wintypes,
)

import win32api
import win32con
import win32ts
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
        r = w._handle_msg(msg, wparam, lparam)
        if r is not None:
            return r
    return user32.DefWindowProcW(hwnd, msg, wparam, lparam) or 0


class LayeredWindow:
    CLASS_NAME = "MouseCircleLayered"
    _class_registered = False

    def __init__(self, size, session_notify=False, visible=True):
        self.size = size
        self.hinst = kernel32.GetModuleHandleW(None)
        self.on_session_change = None
        self.on_display_change = None
        self._session_notify = session_notify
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
        self._create_dib()
        if session_notify:
            wtsapi32.WTSRegisterSessionNotification(self.hwnd, NOTIFY_FOR_THIS_SESSION)
        if visible:
            user32.ShowWindow(self.hwnd, SW_SHOWNOACTIVATE)

    def _create_dib(self):
        bi = BITMAPINFO()
        bi.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
        bi.bmiHeader.biWidth = self.size
        bi.bmiHeader.biHeight = -self.size
        bi.bmiHeader.biPlanes = 1
        bi.bmiHeader.biBitCount = 32
        bi.bmiHeader.biCompression = BI_RGB
        self.bits_ptr = c_void_p()
        screen_dc = user32.GetDC(None)
        self.mem_dc = gdi32.CreateCompatibleDC(screen_dc)
        self.hbitmap = gdi32.CreateDIBSection(
            screen_dc, byref(bi), DIB_RGB_COLORS, byref(self.bits_ptr), None, 0,
        )
        user32.ReleaseDC(None, screen_dc)
        self.old_obj = gdi32.SelectObject(self.mem_dc, self.hbitmap)

    def _handle_msg(self, msg, wparam, lparam):
        if msg == WM_WTSSESSION_CHANGE and self.on_session_change:
            self.on_session_change(int(wparam))
            return 0
        if msg == WM_DISPLAYCHANGE and self.on_display_change:
            self.on_display_change()
            return 0
        if msg == WM_APP_EXIT:
            user32.PostQuitMessage(0)
            return 0
        if msg == WM_DESTROY and self._session_notify:
            user32.PostQuitMessage(0)
            return 0
        return None

    def update_at(self, top_left_x, top_left_y, rgba_bytes):
        ctypes.memmove(self.bits_ptr, rgba_bytes, len(rgba_bytes))
        pt_dst = POINT(top_left_x, top_left_y)
        sz = SIZE(self.size, self.size)
        pt_src = POINT(0, 0)
        blend = BLENDFUNCTION(AC_SRC_OVER, 0, 255, AC_SRC_ALPHA)
        screen_dc = user32.GetDC(None)
        user32.UpdateLayeredWindow(
            self.hwnd, screen_dc, byref(pt_dst), byref(sz),
            self.mem_dc, byref(pt_src), 0, byref(blend), ULW_ALPHA,
        )
        user32.ReleaseDC(None, screen_dc)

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

    def post_exit(self):
        user32.PostMessageW(self.hwnd, WM_APP_EXIT, 0, 0)

    def destroy(self):
        try:
            _windows_by_hwnd.pop(int(self.hwnd), None)
            if self._session_notify:
                wtsapi32.WTSUnRegisterSessionNotification(self.hwnd)
                self._session_notify = False
            gdi32.SelectObject(self.mem_dc, self.old_obj)
            gdi32.DeleteObject(self.hbitmap)
            gdi32.DeleteDC(self.mem_dc)
            user32.DestroyWindow(self.hwnd)
        except Exception:
            pass


# mouse-circle engine (runs in its own thread)
class MouseCircle:
    """Owns every layered window and all render state. Runs on its own thread;
    other threads only flip flags (enabled, request_settings_reload, post_exit)."""

    def __init__(self):
        self.running = True
        self.enabled = CIRCLE_ENABLED
        self.visible = True  # session state
        # Called on the mouse-circle thread after a display mode change,
        # which resets gamma ramps.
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

    def request_settings_reload(self):
        self._settings_pending = True

    def set_enabled(self, value):
        self.enabled = bool(value)

    def _cursor_wanted(self):
        return self.enabled and self.visible and RING_ENABLED

    def _on_session_change(self, code):
        if code == WTS_SESSION_LOCK:
            self.visible = False
        elif code == WTS_SESSION_UNLOCK:
            self.visible = True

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
        old = self.cursor_window
        self.cursor_window = LayeredWindow(
            CURSOR_WINDOW_SIZE, session_notify=True, visible=self._cursor_wanted())
        self.cursor_window.on_session_change = self._on_session_change
        self.cursor_window.on_display_change = self._on_display_change
        self._cursor_shown = self._cursor_wanted()
        self.cursor_window.bring_to_top()
        old.destroy()

    def _on_display_change(self):
        if self.on_display_change:
            self.on_display_change()

    # ripple windows
    def _acquire_ripple_window(self):
        while self._ripple_pool:
            w = self._ripple_pool.pop()
            if w.size == RIPPLE_WINDOW_SIZE:
                return w
            w.destroy()
        return LayeredWindow(RIPPLE_WINDOW_SIZE, visible=False)

    def _release_ripple_window(self, w):
        if w.size == RIPPLE_WINDOW_SIZE and len(self._ripple_pool) < RIPPLE_POOL_MAX:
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

    def _build_ripple_frame(self, color, size, frame_idx, frame_count):
        t = frame_idx / frame_count
        progress = 1 - (1 - (t - 1) ** 2) ** 0.5
        radius = int(RIPPLE_RADIUS * progress)
        fade = max(0.0, 1.0 - t)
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
        return premultiply_bgra(img)

    def _ripple_frame_bytes(self, color, size, frame_idx, frame_count):
        # frame_count is fixed between settings reloads, which clear the cache.
        key = (color, size, frame_idx)
        b = self._ripple_frame_cache.get(key)
        if b is None:
            b = self._build_ripple_frame(color, size, frame_idx, frame_count)
            if self._ripple_cache_bytes + len(b) <= RIPPLE_CACHE_BUDGET:
                self._ripple_frame_cache[key] = b
                self._ripple_cache_bytes += len(b)
        return b

    def _prewarm_jobs(self):
        for color in (_IDLE_RGB, _LEFT_RGB, _RIGHT_RGB, _MIDDLE_RGB):
            yield lambda color=color: self._cursor_bytes(color)
        if not RIPPLE_ENABLED:
            return
        size = RIPPLE_WINDOW_SIZE
        frame_bytes = size * size * 4
        frame_count = _ripple_frame_count()
        for color in (_LEFT_RGB, _RIGHT_RGB, _MIDDLE_RGB):
            for i in range(frame_count):
                if self._ripple_cache_bytes + frame_bytes > RIPPLE_CACHE_BUDGET:
                    return
                yield lambda color=color, i=i: self._ripple_frame_bytes(
                    color, size, i, frame_count)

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
        w = r["window"]
        center = w.size // 2
        w.update_at(
            r["x"] - center, r["y"] - center,
            self._ripple_frame_bytes(r["color"], w.size, frame_idx, frame_count),
        )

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
        try:
            x, y = win32api.GetCursorPos()
        except Exception:
            return
        pressed = self._poll_buttons(x, y)
        if RING_ENABLED:
            color = pressed or _IDLE_RGB
            if not self._cursor_drawn or color != self._last_color:
                self.cursor_window.update_at_cursor(x, y, self._cursor_bytes(color))
                self._cursor_drawn = True
            elif (x, y) != self._last_pos:
                self.cursor_window.move_to_cursor(x, y)
            self._last_pos = (x, y)
            self._last_color = color
        self._render_ripples()

    def post_exit(self):
        self.running = False
        if self.cursor_window is not None:
            self.cursor_window.post_exit()

    def run(self):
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
        while self.running:
            while user32.PeekMessageW(byref(msg), None, 0, 0, PM_REMOVE):
                if msg.message == WM_QUIT:
                    self.running = False
                    break
                user32.TranslateMessage(byref(msg))
                user32.DispatchMessageW(byref(msg))
            if not self.running:
                break
            if self._settings_pending:
                self._apply_settings()
            desired_cursor_shown = self._cursor_wanted()
            if desired_cursor_shown != self._cursor_shown:
                self.cursor_window.show(desired_cursor_shown)
                self._cursor_shown = desired_cursor_shown
                if not desired_cursor_shown:
                    self._cursor_drawn = False
            if self.enabled and self.visible:
                try:
                    self._render()
                except Exception as e:
                    sys.stderr.write(f"render error: {e}\n")
                    time.sleep(0.5)
            elif self.ripples:
                self._release_all_ripples()
            now_mono = time.monotonic()
            if now_mono >= next_topmost:
                if desired_cursor_shown:
                    self.cursor_window.bring_to_top()
                next_topmost = now_mono + TOPMOST_REASSERT_INTERVAL
            next_tick += 1 / TARGET_FPS
            if self.enabled:
                self._run_prewarm(next_tick)
            sleep = next_tick - time.monotonic()
            if sleep > 0:
                time.sleep(sleep)
            else:
                next_tick = time.monotonic()
        self._release_all_ripples()
        for w in self._ripple_pool:
            w.destroy()
        self._ripple_pool = []
        if self.cursor_window is not None:
            self.cursor_window.destroy()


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


def gamma_set_scale(s):
    """Scales every display's hardware gamma ramp by s; False if any display
    refused it.

    The ramp is applied at scan-out, after composition, so the dim covers the
    cursor too and leaves fullscreen flip and VRR alone. The Magnification
    API's full-screen color effect, which spares the cursor, keeps G-SYNC from
    engaging. Windows refuses ramps this far from identity unless
    HKLM\\SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\ICM has
    GdiIcmGammaRange = 256."""
    s = max(0.0, min(1.0, s))
    ramp = (wintypes.WORD * 768)()
    for i in range(256):
        ramp[i] = ramp[256 + i] = ramp[512 + i] = min(65535, round(i * 257 * s))
    ok = True
    for name in _desktop_display_names():
        hdc = gdi32.CreateDCW(name, None, None, None)
        if not hdc:
            ok = False
            continue
        ok = bool(gdi32.SetDeviceGammaRamp(hdc, byref(ramp))) and ok
        gdi32.DeleteDC(hdc)
    return ok


class App:
    def __init__(self):
        self.level = 0
        self.last_nonzero = INITIAL_NONZERO if INITIAL_NONZERO > 0 else 40
        self._anim_job = None
        self._current = 0.0
        self._save_job = None
        self._settings_win = None
        self._gamma_refused_noted = False

        self.root = tk.Tk()
        self.root.withdraw()

        # Clears a ramp left dimmed by a previous run that ended without quitting.
        gamma_set_scale(1.0)

        self.mouse = MouseCircle()
        self.mouse.on_display_change = lambda: self.root.after(0, lambda: self._apply(self._current))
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
                pystray.Menu.SEPARATOR,
                pystray.MenuItem("Quit", self._tray_quit),
            ),
        )
        threading.Thread(target=self.tray.run, daemon=True).start()

        if INITIAL_LEVEL > 0:
            self.root.after(0, lambda: self._set(INITIAL_LEVEL))

    def _apply(self, a):
        self._current = a
        if gamma_set_scale(1.0 - a) or self._gamma_refused_noted:
            return
        self._gamma_refused_noted = True
        try:
            self.tray.notify(
                "Windows refused the dimmed gamma ramp. Set GdiIcmGammaRange = 256 "
                "(REG_DWORD) under HKLM\\SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\ICM "
                "and restart Windows.",
                "MouseCircleDim",
            )
        except Exception:
            pass

    def _set(self, p):
        self.level = p
        if p > 0:
            self.last_nonzero = p
        self._animate_to(p / 100.0, duration_ms=500)
        _cfg["dim"]["LAST_LEVEL"] = str(p)
        _cfg["dim"]["LAST_NONZERO"] = str(self.last_nonzero)
        self._schedule_save()
        try:
            self.tray.update_menu()
        except Exception:
            pass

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
        self._set(0 if self.level > 0 else self.last_nonzero)

    def _toggle_mouse_circle(self):
        self.mouse.set_enabled(not self.mouse.enabled)
        _cfg["circle"]["ENABLED"] = "true" if self.mouse.enabled else "false"
        self._schedule_save()
        try:
            self.tray.update_menu()
        except Exception:
            pass

    def _open_settings(self, _icon=None, _item=None):
        self.root.after(0, self._show_settings_window)

    def _show_settings_window(self):
        if self._settings_win is not None and self._settings_win.winfo_exists():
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

        def reset_all():
            batch["active"] = True
            try:
                for a in reset_actions:
                    a()
            finally:
                batch["active"] = False
            apply_changes()

        for row, (key, label, kind, lo, hi, step) in enumerate(CIRCLE_FIELDS):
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

        btns = tk.Frame(frame)
        btns.grid(row=len(CIRCLE_FIELDS), column=0, columnspan=2, sticky="ew", pady=(10, 0))
        tk.Button(btns, text="Defaults", command=reset_all).pack(side="left", padx=4)
        tk.Button(btns, text="Close", command=lambda: on_close()).pack(side="right", padx=4)

        def on_close():
            self._flush_save()
            win.destroy()
            self._settings_win = None

        win.protocol("WM_DELETE_WINDOW", on_close)

    def _tray_quit(self, _icon, _item):
        self.root.after(0, self.quit)

    def quit(self):
        try:
            self._flush_save()
        except Exception:
            pass
        try:
            self.mouse.post_exit()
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
    App().run()
