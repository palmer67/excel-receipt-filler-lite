from __future__ import annotations

import json
import hashlib
import os
from pathlib import Path
import shutil
import socket
import sys


def resource_root() -> Path:
    return Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[1]))


def portable_templates_root() -> Path:
    """随程序目录的可编辑模板文件夹（EXE 同级的 templates）。"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent / "templates"
    return Path(__file__).resolve().parents[1] / "portable_templates"


def user_root() -> Path:
    root = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "ExcelEntryOffline"
    root.mkdir(parents=True, exist_ok=True)
    return root


def enforce_offline():
    """The desktop process has no network use, including dependency checks."""
    os.environ["PADDLE_PDX_DISABLE_MODEL_SOURCE_CHECK"] = "True"
    os.environ["DISABLE_MODEL_SOURCE_CHECK"] = "True"
    os.environ["HF_HUB_OFFLINE"] = "1"
    os.environ["PADDLE_PDX_MODEL_SOURCE"] = "BOS"
    os.environ["FLAGS_use_mkldnn"] = "0"
    os.environ["OMP_NUM_THREADS"] = "4"
    os.environ["PADDLE_PDX_CACHE_HOME"] = str(user_root() / "cache")

    def blocked(*args, **kwargs):
        raise OSError("离线工具禁止网络连接；请使用随程序分发的本地模型")

    socket.socket.connect = blocked
    socket.socket.connect_ex = blocked
    socket.create_connection = blocked


def model_options():
    root = resource_root() / "models"
    manifest_path = root / "manifest.json"
    if not manifest_path.is_file():
        raise RuntimeError("缺少本地模型清单 models/manifest.json，请修复完整程序目录；不会自动下载")
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    options = {}
    for role, item in manifest.items():
        folder = (root / item["path"]).resolve()
        if not folder.is_relative_to(root.resolve()):
            raise RuntimeError("模型路径超出 models 目录")
        for name in ("inference.json", "inference.pdiparams", "inference.yml"):
            if not (folder / name).is_file():
                raise RuntimeError(f"本地模型不完整：{item['name']}/{name}；请修复程序目录")
        if os.name == "nt" and not str(folder).isascii():
            folder = _stage_ascii_model(folder, item)
        options[role + "_model_name"] = item["name"]
        options[role + "_model_dir"] = str(folder)
    required = {"text_detection", "text_recognition"}
    if set(manifest) != required:
        raise RuntimeError("模型清单不完整或版本不匹配；请修复完整程序目录")
    return options


_OCR_AVAILABLE = None


def ocr_available() -> bool:
    """是否具备本地 OCR 能力（精简版不带模型与 Paddle 运行时）。

    以 models/manifest.json 是否存在为判据：完整版打包时会带上，精简版不带。
    结果只在首次调用时判断并缓存。开发机上可用 EXCEL_ENTRY_NO_OCR=1 强制关闭，
    便于不开打包也能验证精简版的界面与提示。
    """
    global _OCR_AVAILABLE
    if _OCR_AVAILABLE is None:
        if os.environ.get("EXCEL_ENTRY_NO_OCR") == "1":
            _OCR_AVAILABLE = False
        else:
            _OCR_AVAILABLE = (resource_root() / "models" / "manifest.json").is_file()
    return _OCR_AVAILABLE


def _stage_ascii_model(source: Path, item: dict) -> Path:
    """Paddle's Windows native loader cannot open model paths containing Unicode."""
    destination = user_root() / "models" / item["name"]
    if not str(destination).isascii():
        raise RuntimeError("当前用户目录包含非 ASCII 字符，Paddle 无法加载 OCR 模型；请将 Windows 用户目录或工具运行位置改为纯英文路径后重试")
    destination.mkdir(parents=True, exist_ok=True)
    for name, expected_hash in item["sha256"].items():
        source_file = source / name
        digest = hashlib.sha256(source_file.read_bytes()).hexdigest()
        if digest != expected_hash:
            raise RuntimeError(f"随程序分发的模型校验失败：{item['name']}/{name}；请重新解压完整程序目录")
        destination_file = destination / name
        if not destination_file.is_file() or hashlib.sha256(destination_file.read_bytes()).hexdigest() != expected_hash:
            shutil.copy2(source_file, destination_file)
    return destination


def settings_path() -> Path:
    return user_root() / "settings.json"


def load_settings() -> dict:
    path = settings_path()
    if path.is_file():
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def save_settings(data: dict) -> None:
    path = settings_path()
    temporary = path.with_suffix(".tmp")
    temporary.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    temporary.replace(path)
