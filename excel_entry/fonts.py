"""随程序内置的原版字体：导出明细表 PDF 前自动装进当前用户字体，WPS 才能按原版排版。

官方医保 / 生育 / 养老 / 工伤明细 PDF 整表用 STSong-Light（Adobe 中文版宋体，
PostScript 名 AdobeSongStd-Light）。Windows 不自带该字体，所以仓库
``assets/fonts/AdobeSongStd-Light.otf`` 随工具打包内置：首次导出前复制到用户字体
目录（%LOCALAPPDATA%\\Microsoft\\Windows\\Fonts）、写当前用户的字体注册表并通知
系统加载；已经装过则只做加载，重复调用无副作用。模板里的字体族名
``Adobe 宋体 Std L`` 必须与 ``FONT_FAMILY`` 保持一致。
"""
from __future__ import annotations

import os
from pathlib import Path
import shutil
import sys

from .runtime import resource_root

FONT_FAMILY = "Adobe 宋体 Std L"
FONT_FILENAME = "AdobeSongStd-Light.otf"
_FONT_KEY = r"Software\Microsoft\Windows NT\CurrentVersion\Fonts"


def bundled_font_path() -> Path:
    """内置字体文件路径（开发时为仓库根目录，打包后为 PyInstaller 资源目录）。"""
    return resource_root() / "assets" / "fonts" / FONT_FILENAME


def user_fonts_directory() -> Path:
    local = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
    return Path(local) / "Microsoft" / "Windows" / "Fonts"


def _is_windows() -> bool:
    return sys.platform == "win32"


def _register_font(target: Path, rewrite: bool = False) -> bool:
    """写 HKCU 字体注册表并让系统立即加载字体；返回是否新写了注册表。"""
    import ctypes
    import winreg

    written = False
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, _FONT_KEY) as key:
        value_name = f"{FONT_FAMILY} (OpenType)"
        try:
            existing, _ = winreg.QueryValueEx(key, value_name)
        except FileNotFoundError:
            existing = None
        if rewrite or existing != str(target):
            winreg.SetValueEx(key, value_name, 0, winreg.REG_SZ, str(target))
            written = True
    # 立即加载到当前会话，已加载时重复调用只是增加引用计数
    ctypes.windll.gdi32.AddFontResourceW(str(target))
    if written:
        HWND_BROADCAST, WM_FONTCHANGE = 0xFFFF, 0x001D
        ctypes.windll.user32.SendMessageTimeoutW(
            HWND_BROADCAST, WM_FONTCHANGE, 0, 0, 0x0002, 1000, None)
    return written


def ensure_bundled_font() -> str:
    """确保内置字体已安装并对当前会话可用。

    返回 ``installed``（本次新装/新注册）、``present``（之前已装，仅确保加载）、
    ``skipped``（非 Windows）、``missing``（包内缺字体文件）或 ``failed``（安装出错，
    不阻塞导出，WPS 会回退到其它字体）。
    """
    if not _is_windows():
        return "skipped"
    source = bundled_font_path()
    if not source.is_file():
        return "missing"
    target = user_fonts_directory() / FONT_FILENAME
    try:
        installed = False
        if not target.is_file() or target.stat().st_size != source.stat().st_size:
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source, target)
            installed = True
        written = _register_font(target, rewrite=installed)
        return "installed" if (installed or written) else "present"
    except Exception:
        return "failed"
