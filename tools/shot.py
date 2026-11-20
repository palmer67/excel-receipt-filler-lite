"""Capture the running app window for visual review."""
from __future__ import annotations

import ctypes
import ctypes.wintypes as wt
import os
import sys
import time

from PIL import ImageGrab

user32 = ctypes.windll.user32
user32.SetProcessDPIAware()

TARGET_PID = int(sys.argv[1]) if len(sys.argv) > 1 and sys.argv[1].isdigit() and int(sys.argv[1]) > 1 else None
OUT = sys.argv[2] if len(sys.argv) > 2 else "shot.png"
NEEDLE = os.environ.get("SHOT_TITLE", "资料转 Excel")

found = []


@ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)
def _callback(hwnd, _lparam):
    if not user32.IsWindowVisible(hwnd):
        return True
    pid = wt.DWORD()
    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    if TARGET_PID is not None and pid.value != TARGET_PID:
        return True
    length = user32.GetWindowTextLengthW(hwnd)
    if length <= 0:
        return True
    buffer = ctypes.create_unicode_buffer(length + 1)
    user32.GetWindowTextW(hwnd, buffer, length + 1)
    if TARGET_PID is None and NEEDLE not in buffer.value:
        return True
    found.append((hwnd, buffer.value))
    return True


user32.EnumWindows(_callback, 0)
if not found:
    print("NO_WINDOW")
    raise SystemExit(1)

hwnd, title = found[0]
HWND_TOPMOST = -1
HWND_NOTOPMOST = -2
SWP_FLAGS = 0x0001 | 0x0002
user32.ShowWindow(hwnd, 9)
user32.SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_FLAGS)
user32.SetForegroundWindow(hwnd)
time.sleep(0.8)

rect = wt.RECT()
user32.GetWindowRect(hwnd, ctypes.byref(rect))
left, top = rect.left, rect.top
width, height = rect.right - rect.left, rect.bottom - rect.top
print(f"TITLE={title}")
print(f"RECT={left},{top} {width}x{height}")

image = ImageGrab.grab(bbox=(left, top, left + width, top + height), all_screens=True)
image.save(OUT)
user32.SetWindowPos(hwnd, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_FLAGS)
print(f"SAVED {OUT} {image.size}")
