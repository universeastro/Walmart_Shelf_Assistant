"""Check visible startup window icons against the shipped ICO on Windows."""

import argparse
import ctypes as c
from ctypes import wintypes as w
import os
from pathlib import Path
import subprocess
import tempfile
import time


user = c.WinDLL("user32", use_last_error=True)
gdi = c.WinDLL("gdi32", use_last_error=True)
callback_type = c.WINFUNCTYPE(w.BOOL, w.HWND, w.LPARAM)


def signature(dll, name, result, *args):
    fn = getattr(dll, name)
    fn.restype = result
    fn.argtypes = args
    return fn


enum = signature(user, "EnumWindows", w.BOOL, callback_type, w.LPARAM)
pid_for = signature(user, "GetWindowThreadProcessId", w.DWORD, w.HWND, c.POINTER(w.DWORD))
visible = signature(user, "IsWindowVisible", w.BOOL, w.HWND)
send = signature(user, "SendMessageW", c.c_ssize_t, w.HWND, w.UINT, w.WPARAM, w.LPARAM)
post = signature(user, "PostMessageW", w.BOOL, w.HWND, w.UINT, w.WPARAM, w.LPARAM)
class_value = signature(user, "GetClassLongPtrW", c.c_size_t, w.HWND, c.c_int)
window_text = signature(user, "GetWindowTextW", c.c_int, w.HWND, w.LPWSTR, c.c_int)
window_class = signature(user, "GetClassNameW", c.c_int, w.HWND, w.LPWSTR, c.c_int)
load_icon = signature(user, "LoadImageW", w.HANDLE, w.HINSTANCE, w.LPCWSTR, w.UINT, c.c_int, c.c_int, w.UINT)
destroy_icon = signature(user, "DestroyIcon", w.BOOL, w.HANDLE)
draw = signature(user, "DrawIconEx", w.BOOL, w.HDC, c.c_int, c.c_int, w.HANDLE, c.c_int, c.c_int, w.UINT, w.HBRUSH, w.UINT)
dc_new = signature(gdi, "CreateCompatibleDC", w.HDC, w.HDC)
dc_delete = signature(gdi, "DeleteDC", w.BOOL, w.HDC)
dib_new = signature(gdi, "CreateDIBSection", w.HBITMAP, w.HDC, c.c_void_p, w.UINT, c.POINTER(c.c_void_p), w.HANDLE, w.DWORD)
select = signature(gdi, "SelectObject", w.HANDLE, w.HDC, w.HANDLE)
delete = signature(gdi, "DeleteObject", w.BOOL, w.HANDLE)
flush = signature(gdi, "GdiFlush", w.BOOL)


def pixels(icon, size):
    # BITMAPINFOHEADER: top-down 32-bit DIB, rendered over the same background.
    import struct

    info = c.create_string_buffer(struct.pack("<IiiHHIIiiII", 40, size, -size, 1, 32, 0, 0, 0, 0, 0, 0))
    dc = dc_new(None)
    bits = c.c_void_p()
    bitmap = dib_new(dc, info, 0, c.byref(bits), None, 0)
    if not bitmap:
        dc_delete(dc)
        raise c.WinError(c.get_last_error())
    previous = select(dc, bitmap)
    try:
        c.memset(bits, 255, size * size * 4)
        if not draw(dc, 0, 0, icon, size, size, 0, None, 3):
            raise c.WinError(c.get_last_error())
        flush()
        return c.string_at(bits, size * size * 4)
    finally:
        select(dc, previous)
        delete(bitmap)
        dc_delete(dc)


def windows(pid):
    result = []

    @callback_type
    def visit(hwnd, _):
        owner = w.DWORD()
        pid_for(hwnd, c.byref(owner))
        if owner.value == pid and visible(hwnd):
            result.append(hwnd)
        return True

    enum(visit, 0)
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("exe", type=Path)
    parser.add_argument("--runs", type=int, default=3)
    args = parser.parse_args()
    exe = args.exe.resolve()
    icon_path = exe.parent / "_internal" / "assets" / "app_icon.ico"
    expected = {}
    for size in (16, 32):
        icon = load_icon(None, str(icon_path), 1, size, size, 0x10)
        if not icon:
            raise c.WinError(c.get_last_error())
        try:
            expected[size] = pixels(icon, size)
        finally:
            destroy_icon(icon)

    for run in range(args.runs):
        # Exercise the installed bundle without reading/writing personal settings.
        with tempfile.TemporaryDirectory(prefix="wsa_icon_check_") as config:
            env = dict(os.environ, LOCALAPPDATA=config)
            process = subprocess.Popen([str(exe)], cwd=exe.parent, env=env)
            count = 0
            first = None
            deadline = time.monotonic() + 15
            try:
                while time.monotonic() < deadline:
                    if process.poll() is not None:
                        raise AssertionError(f"App exited during startup: {process.returncode}")
                    for hwnd in windows(process.pid):
                        first = first or time.monotonic()
                        for kind, index, size in ((0, -34, 16), (1, -14, 32)):
                            icon = send(hwnd, 0x7F, kind, 0) or class_value(hwnd, index)
                            name, cls = c.create_unicode_buffer(256), c.create_unicode_buffer(256)
                            window_text(hwnd, name, 256)
                            window_class(hwnd, cls, 256)
                            assert icon, f"No {size}px icon on visible window {name.value!r} ({cls.value})"
                            actual = pixels(icon, size)
                            # Tk and LoadImage resample the small icon differently.
                            # Compare RGB over white; the large icon must be exact.
                            error = sum(
                                abs(a - b) for i, (a, b) in enumerate(zip(actual, expected[size]))
                                if i % 4 != 3
                            ) / (size * size * 3)
                            assert error <= (8 if size == 16 else 0), (
                                f"Old/different {size}px icon on visible window (RGB error {error:.2f})"
                            )
                            count += 1
                    if first and time.monotonic() - first >= 1.5:
                        break
                    time.sleep(0.01)
                assert count, "No visible application window appeared"
                print(f"Run {run + 1}: PASS, {count} icon samples match shipped ICO")
            finally:
                for hwnd in windows(process.pid):
                    post(hwnd, 0x10, 0, 0)
                try:
                    process.wait(timeout=5)
                except subprocess.TimeoutExpired:
                    process.terminate()
                    process.wait(timeout=5)


if __name__ == "__main__":
    main()
