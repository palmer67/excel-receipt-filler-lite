"""「PDF 叠图」险种位置预设：养老 / 工伤 / 医保 / 生育缴费明细表的章与二维码叠放参数。

坐标单位 mm，原点在页面左上角（与 pdf_stamp 模块一致），数值来自官方 YD PDF 实测：
- 养老 / 工伤：二维码放第 1 页左上角，使用带白边原图（高 17.64mm）；公章每页都放；
- 医保 / 生育：官方样本无二维码，只每页放医保公章（750×595pt 纸张同坐标）。

换公司只换图片路径时，可自动记忆各险种对应角色（qr / stamp）的自定义图片路径，
位置与尺寸仍沿用预设，不随公司变化。
"""
from __future__ import annotations

from pathlib import Path

from .runtime import resource_root

STAMP_PRESET_ORDER = ("pension", "injury", "medical", "maternity")

STAMP_PRESETS = {
    "pension": {
        "label": "养老缴费明细",
        "items": [
            {"role": "qr", "role_label": "二维码（带白边）", "file": "养老工伤二维码.png",
             "x": "17.64", "y": "7.06", "width": "14.11", "height": "17.64",
             "page": "1", "layer": "below"},
            {"role": "stamp", "role_label": "公章", "file": "养老工伤章.png",
             "x": "222.21", "y": "30.18", "width": "34.85", "height": "34.85",
             "page": "", "layer": "below"},
        ],
    },
    "injury": {
        "label": "工伤缴费明细",
        "items": [
            {"role": "qr", "role_label": "二维码（带白边）", "file": "工伤二维码.png",
             "x": "17.64", "y": "7.06", "width": "14.11", "height": "17.64",
             "page": "1", "layer": "below"},
            {"role": "stamp", "role_label": "公章", "file": "工伤章.png",
             "x": "222.21", "y": "30.00", "width": "34.85", "height": "34.85",
             "page": "", "layer": "below"},
        ],
    },
    "medical": {
        "label": "医保缴费明细",
        "items": [
            {"role": "stamp", "role_label": "公章", "file": "泉州医保章.png",
             "x": "194.03", "y": "5.29", "width": "52.92", "height": "52.92",
             "page": "", "layer": "below"},
        ],
    },
    "maternity": {
        "label": "生育缴费明细",
        "items": [
            {"role": "stamp", "role_label": "公章", "file": "泉州医保章.png",
             "x": "194.03", "y": "5.29", "width": "52.92", "height": "52.92",
             "page": "", "layer": "below"},
        ],
    },
}

FULL_LABELS = {"pension": "养老保险", "injury": "工伤保险", "medical": "医疗保险", "maternity": "生育保险"}

_LABEL_TO_KEY = {spec["label"]: key for key, spec in STAMP_PRESETS.items()}
_LABEL_TO_KEY.update({v: k for k, v in FULL_LABELS.items()})
_LABEL_TO_KEY.update({"养老": "pension", "工伤": "injury", "医保": "medical", "生育": "maternity"})


def preset_key_for_label(label: str) -> str:
    text = str(label or "").strip()
    if text in STAMP_PRESETS:
        return text
    if text in _LABEL_TO_KEY:
        return _LABEL_TO_KEY[text]
    raise ValueError(f"未知的叠图预设：{text or '空'}")


def preset_full_labels() -> list[str]:
    return [FULL_LABELS[key] for key in STAMP_PRESET_ORDER]


def preset_full_label(label_or_key: str) -> str:
    return FULL_LABELS[preset_key_for_label(label_or_key)]


def default_preset_image(filename: str) -> str:
    return str((resource_root() / "assets" / "stamp_presets" / filename).resolve())


def preset_labels() -> list[str]:
    return [STAMP_PRESETS[key]["label"] for key in STAMP_PRESET_ORDER]


def preset_overlay_rows(label_or_key: str, saved_images: dict | None = None,
                        use_default_images: bool = False) -> list[dict]:
    """生成可直接传给 add_stamp_row 的行配置。

    saved_images 形如 {"qr": path, "stamp": path}：默认沿用用户上次为该险种改过的图片路径，
    位置/尺寸/页码始终使用预设；use_default_images=True 时强制使用内置默认图片。
    """
    key = preset_key_for_label(label_or_key)
    saved_images = saved_images if isinstance(saved_images, dict) else {}
    rows = []
    for spec in STAMP_PRESETS[key]["items"]:
        image = str(saved_images.get(spec["role"]) or "").strip()
        if use_default_images or not image:
            image = default_preset_image(spec["file"])
        rows.append({
            "image": image, "x": spec["x"], "y": spec["y"],
            "width": spec["width"], "height": spec["height"],
            "page": spec["page"], "layer": spec["layer"],
            "preset_key": key, "preset_role": spec["role"],
        })
    return rows


def preset_item_specs(label_or_key: str) -> list[dict]:
    return [dict(item) for item in STAMP_PRESETS[preset_key_for_label(label_or_key)]["items"]]


def saved_images_for(settings: dict, label_or_key: str) -> dict:
    key = preset_key_for_label(label_or_key)
    store = settings.get("stamp_presets") if isinstance(settings, dict) else None
    saved = store.get(key) if isinstance(store, dict) else None
    return {k: str(v).strip() for k, v in saved.items() if v} if isinstance(saved, dict) else {}


def save_preset_role_image(settings: dict, label_or_key: str, role: str, image: str) -> dict:
    """显式保存某险种某角色（qr/stamp）的自定义图片；image 为空则清除自定义、恢复内置默认。"""
    key = preset_key_for_label(label_or_key)
    store = settings.get("stamp_presets")
    store = {k: dict(v) for k, v in store.items() if isinstance(v, dict)} if isinstance(store, dict) else {}
    bucket = store.setdefault(key, {})
    image = str(image or "").strip()
    if image:
        bucket[role] = image
    else:
        bucket.pop(role, None)
    settings["stamp_presets"] = store
    return settings


def remember_preset_images(settings: dict, rows_config: list[dict],
                           rows_runtime: list[dict]) -> dict:
    """从叠图行中收集带预设标记的自定义图片路径，更新 settings['stamp_presets'] 并返回该字典。

    注意：若行里用的是内置默认图，不覆盖用户已保存的自定义路径——否则勾选
    「强制用内置默认图」后保存设置会把换公司自定义的图片记忆冲掉。
    """
    store = settings.get("stamp_presets")
    store = {k: dict(v) for k, v in store.items() if isinstance(v, dict)} if isinstance(store, dict) else {}
    defaults_by_key_role = {
        (key, spec["role"]): str(Path(default_preset_image(spec["file"])).resolve())
        for key, preset in STAMP_PRESETS.items() for spec in preset["items"]
    }
    for row_runtime, cfg in zip(rows_runtime, rows_config):
        key = cfg.get("preset_key") or row_runtime.get("preset_key")
        role = cfg.get("preset_role") or row_runtime.get("preset_role")
        if key in STAMP_PRESETS and role:
            image = str(cfg.get("image") or "").strip()
            if image and str(Path(image).resolve()) != defaults_by_key_role.get((key, role)):
                store.setdefault(key, {})[role] = image
    settings["stamp_presets"] = store
    return store
