"""Self-check and bench for mousecircledim.pyw. Windows only.

Run with the app's venv Python (the module bootstraps into that venv):

    %USERPROFILE%\\venvs\\.venv_mousecircledim\\Scripts\\python.exe dev\\selfcheck.py [path\\to\\mousecircledim.pyw] [--seconds N]

It never changes gamma, the registry or the cursor. It reads each display's
gamma ramp, and runs the mouse circle for a few seconds, so the ring shows at
the cursor and one ripple of each color plays where the cursor is. Keep the
mouse still during the idle measurement.
"""
import ctypes
import importlib.machinery
import importlib.util
import sys

sys.dont_write_bytecode = True  # keep __pycache__ out of the synced folder

import threading
import time
from ctypes import wintypes
from pathlib import Path


def load(path):
    loader = importlib.machinery.SourceFileLoader("mcd_under_test", str(path))
    spec = importlib.util.spec_from_loader(loader.name, loader)
    mod = importlib.util.module_from_spec(spec)
    loader.exec_module(mod)
    return mod


class PROCESS_MEMORY_COUNTERS(ctypes.Structure):
    _fields_ = [("cb", wintypes.DWORD), ("PageFaultCount", wintypes.DWORD),
                ("PeakWorkingSetSize", ctypes.c_size_t), ("WorkingSetSize", ctypes.c_size_t),
                ("QuotaPeakPagedPoolUsage", ctypes.c_size_t), ("QuotaPagedPoolUsage", ctypes.c_size_t),
                ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t), ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
                ("PagefileUsage", ctypes.c_size_t), ("PeakPagefileUsage", ctypes.c_size_t)]


def working_set_mb():
    c = PROCESS_MEMORY_COUNTERS()
    c.cb = ctypes.sizeof(c)
    ctypes.windll.psapi.GetProcessMemoryInfo(
        ctypes.windll.kernel32.GetCurrentProcess(), ctypes.byref(c), c.cb)
    return c.WorkingSetSize / 1e6


def cpu_seconds():
    t = time.process_time()
    return t


def main():
    args = sys.argv[1:]
    seconds = 10.0
    if "--seconds" in args:
        i = args.index("--seconds")
        seconds = float(args[i + 1])
        del args[i:i + 2]
    path = Path(args[0]) if args else Path(__file__).resolve().parent.parent / "mousecircledim.pyw"
    m = load(path)
    new = hasattr(m, "gamma_reset_displays")
    print(f"module: {path} ({'new' if new else 'old'} version)")
    ok = True

    # Gamma, read only.
    ramp = (wintypes.WORD * 768)()
    level = m._cfg["dim"].getint("LAST_LEVEL")
    for name in m._desktop_display_names():
        hdc = m.gdi32.CreateDCW(name, None, None, None)
        got = ctypes.windll.gdi32.GetDeviceGammaRamp(hdc, ctypes.byref(ramp)) if hdc else 0
        if hdc:
            m.gdi32.DeleteDC(hdc)
        if not got:
            print(f"gamma {name}: could not read")
            continue
        dev_id = max(abs(ramp[c * 256 + i] - i * 257) for c in range(3) for i in range(256))
        top = [ramp[255], ramp[511], ramp[767]]
        print(f"gamma {name}: top entries {top}, max distance from identity {dev_id}")
    if new:
        print(f"GdiIcmGammaRange: {m.read_gamma_range()}")
        for pct in (0, level or 30):
            print(f"gamma_reset_displays at {pct}%: {m.gamma_reset_displays(1 - pct / 100)}")

    # Ripple cache size, computed the old way for comparison.
    n = m._ripple_frame_count()
    full = m.RIPPLE_WINDOW_SIZE ** 2 * 4
    print(f"ripple window {m.RIPPLE_WINDOW_SIZE}px, {n} frames/color; "
          f"full-size cache would be {3 * n * full / 1e6:.1f} MB")
    if new:
        sizes = [m._ripple_frame_size(m._ripple_progress(i, n)[0]) for i in range(n)]
        bad = [s for s in sizes if s % 2 == 0 or s > m.RIPPLE_WINDOW_SIZE]
        print(f"cropped cache: {3 * sum(s * s * 4 for s in sizes) / 1e6:.1f} MB, "
              f"{len(set(sizes))} distinct sizes, bad sizes: {bad}")
        ok = ok and not bad

    # Run the mouse circle and count loop wakeups while the cursor is still.
    mc = m.MouseCircle()
    mc.enabled = True  # even if the circle is switched off in the INI
    renders = {"n": 0}
    orig_render = mc._render

    def counting_render():
        renders["n"] += 1
        return orig_render()
    mc._render = counting_render
    ulw_fail = {"n": 0}
    raw_seen = {"on": False}
    if new:
        real_set_raw = mc._set_raw_input

        def spy_set_raw(on):
            r = real_set_raw(on)
            raw_seen["on"] = raw_seen["on"] or r
            return r
        mc._set_raw_input = spy_set_raw

    t = threading.Thread(target=mc.run, daemon=True)
    t.start()
    mc._ready.wait(5)
    # Let prewarm finish.
    deadline = time.monotonic() + 20
    while mc._prewarm is not None and time.monotonic() < deadline:
        time.sleep(0.2)
    time.sleep(1.0)
    cache = (mc.cache_bytes() if new else
             mc._ripple_cache_bytes + sum(len(b) for b in mc._cursor_tile_cache.values()))
    print(f"prewarm done: {mc._prewarm is None}, cache {cache / 1e6:.1f} MB, "
          f"working set {working_set_mb():.1f} MB")
    if new:
        pn = mc.cursor_window._power_notify
        print(f"monitor power notification registered: {bool(pn)}")
        ok = ok and bool(pn)

    r0, c0, w0 = renders["n"], cpu_seconds(), time.monotonic()
    time.sleep(seconds)
    r1, c1, w1 = renders["n"], cpu_seconds(), time.monotonic()
    wall = w1 - w0
    print(f"idle {wall:.1f}s: {(r1 - r0) / wall:.1f} frames/s, "
          f"process CPU {100 * (c1 - c0) / wall:.2f}% of one core")
    if new:
        print(f"raw input sink went on while idle: {raw_seen['on']}")

    mc.post_exit()
    t.join(3)
    print(f"mouse thread stopped: {not t.is_alive()}")

    if new:
        # Draw every ripple frame through the shared scratch DIBs, on a
        # thread of our own, and check UpdateLayeredWindow accepts each.
        real_ulw = m.user32.UpdateLayeredWindow
        result = {}

        def ripple_test():
            def ulw(*a):
                r = real_ulw(*a)
                if not r:
                    ulw_fail["n"] += 1
                return r
            m.user32.UpdateLayeredWindow = ulw
            try:
                mc2 = m.MouseCircle()
                mc2.cursor_window = None
                x, y = m.win32api.GetCursorPos()
                frames = 0
                for color in (m._LEFT_RGB, m._RIGHT_RGB, m._MIDDLE_RGB):
                    w = mc2._acquire_ripple_window()
                    w.show(True)
                    r = {"color": color, "x": x, "y": y, "window": w}
                    for i in range(n):
                        mc2._show_ripple_frame(r, i, n)
                        frames += 1
                        time.sleep(1 / m.TARGET_FPS)
                    w.destroy()
                result["frames"] = frames
                result["scratch_dibs"] = len(m._scratch_dibs)
                m._free_scratch_dibs()
            finally:
                m.user32.UpdateLayeredWindow = real_ulw

        rt = threading.Thread(target=ripple_test)
        rt.start()
        rt.join(30)
        print(f"ripple frames drawn: {result.get('frames')}, scratch DIBs used: "
              f"{result.get('scratch_dibs')}, UpdateLayeredWindow failures: {ulw_fail['n']}")
        ok = ok and result.get("frames") == 3 * n and ulw_fail["n"] == 0

    print("RESULT:", "PASS" if ok else "FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
