"""Windows 单实例运行保护：重复启动时激活已有窗口并退出新进程，避免桌面出现多个工具窗口。"""
from __future__ import annotations

import ctypes
import os

MUTEX_NAME = r"Local\ExcelEntryOffline_TicketAssistant_SingleInstance"
ERROR_ALREADY_EXISTS = 183
_WINDOW_TITLE_PREFIX = "票单助手 "

_mutex_handle = None


def _find_existing_window():
    user32 = ctypes.windll.user32
    found = []

    @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    def _enum_proc(hwnd, lparam):
        if not user32.IsWindowVisible(hwnd):
            return True
        length = user32.GetWindowTextLengthW(hwnd)
        if length <= 0:
            return True
        buf = ctypes.create_unicode_buffer(length + 2)
        user32.GetWindowTextW(hwnd, buf, length + 1)
        if buf.value.startswith(_WINDOW_TITLE_PREFIX):
            found.append(hwnd)
        return True

    user32.EnumWindows(_enum_proc, 0)
    return found[0] if found else None


def _activate_existing_window(hwnd) -> None:
    if not hwnd:
        return
    user32 = ctypes.windll.user32
    # 若主窗口被最小化先恢复；同时尝试把前台权限交给目标窗口
    user32.ShowWindow(hwnd, 9)  # SW_RESTORE
    try:
        user32.SetForegroundWindow(hwnd)
    except Exception:
        pass


def acquire_single_instance() -> bool:
    """获取单实例互斥锁；已有实例在运行时激活旧窗口并返回 False。非 Windows 直接返回 True。"""
    global _mutex_handle
    if os.name != "nt" or os.environ.get("EXCEL_ENTRY_ALLOW_MULTI_INSTANCE") == "1":
        return True
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    handle = kernel32.CreateMutexW(None, False, MUTEX_NAME)
    if not handle:
        # 创建失败时宁可允许启动也不把用户挡在门外
        return True
    err = ctypes.get_last_error()
    if err == ERROR_ALREADY_EXISTS:
        kernel32.CloseHandle(handle)
        hwnd = _find_existing_window()
        _activate_existing_window(hwnd)
        return False
    _mutex_handle = handle
    return True
