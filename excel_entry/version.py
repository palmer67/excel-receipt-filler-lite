from __future__ import annotations

from datetime import datetime
import json

from .runtime import resource_root

try:
    from . import __version__
except ImportError:
    __version__ = "1.2.0"


def build_metadata():
    path = resource_root() / "build-info.json"
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        built_at = datetime.fromisoformat(data["built_at"])
        return {"built_at": built_at, "edition": str(data.get("edition", "full"))}
    except (OSError, ValueError, KeyError, TypeError):
        return None


def app_version():
    return __version__


def build_label():
    """“正式版”/“精简版” for packaged builds, “开发版” when running from source."""
    metadata = build_metadata()
    if not metadata:
        return "开发版"
    return "精简版" if metadata.get("edition") == "lite" else "正式版"
