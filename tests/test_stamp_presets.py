from pathlib import Path

import pytest

from excel_entry import pdf_stamp, stamp_presets


def test_all_four_presets_use_expected_images_and_geometry():
    pension = stamp_presets.preset_overlay_rows("养老缴费明细")
    assert len(pension) == 2
    qr, seal = pension
    # 二维码选带白边原图，只放第 1 页
    assert qr["image"].endswith("养老工伤二维码.png")
    assert "_裁白边" not in qr["image"]
    assert (qr["x"], qr["y"], qr["width"], qr["height"], qr["page"]) == ("17.64", "7.06", "14.11", "17.64", "1")
    assert (seal["x"], seal["y"], seal["width"], seal["height"], seal["page"]) == (
        "222.21", "30.18", "34.85", "34.85", "")

    injury = stamp_presets.preset_overlay_rows("injury")
    assert injury[0]["image"].endswith("工伤二维码.png")
    assert (injury[1]["x"], injury[1]["y"], injury[1]["height"]) == ("222.21", "30.00", "34.85")

    for label in ("医保缴费明细", "生育缴费明细"):
        rows = stamp_presets.preset_overlay_rows(label)
        assert len(rows) == 1 and rows[0]["preset_role"] == "stamp"
        assert rows[0]["image"].endswith("泉州医保章.png")
        assert (rows[0]["x"], rows[0]["y"], rows[0]["width"], rows[0]["height"], rows[0]["page"]) == (
            "194.03", "5.29", "52.92", "52.92", "")

    # 所有内置默认图片文件都存在，且能通过叠图配置合法性校验
    for label in stamp_presets.preset_labels():
        rows = stamp_presets.preset_overlay_rows(label)
        for row in rows:
            assert Path(row["image"]).is_file()
        normalized = pdf_stamp.normalize_overlay_configs(rows)
        assert all(item["layer"] == "below" for item in normalized)
    assert pdf_stamp.overlay_applies_to_page(pdf_stamp.normalize_overlay_configs(pension)[0], 1) is True
    assert pdf_stamp.overlay_applies_to_page(pdf_stamp.normalize_overlay_configs(pension)[0], 2) is False


def test_custom_images_remembered_per_role_and_can_reset_to_default():
    custom = {"qr": "D:/new_company/new_qr.png", "stamp": "D:/new_company/new_seal.png"}
    rows = stamp_presets.preset_overlay_rows("养老缴费明细", saved_images=custom)
    assert rows[0]["image"] == custom["qr"] and rows[1]["image"] == custom["stamp"]
    # 位置不随换公司改变
    assert (rows[0]["height"], rows[1]["x"], rows[1]["y"]) == ("17.64", "222.21", "30.18")

    default_rows = stamp_presets.preset_overlay_rows("养老缴费明细", saved_images=custom,
                                                     use_default_images=True)
    assert default_rows[0]["image"].endswith("养老工伤二维码.png")

    settings = {}
    merged = stamp_presets.remember_preset_images(
        settings, rows, [{"preset_key": r["preset_key"], "preset_role": r["preset_role"]} for r in rows])
    assert merged["pension"] == custom
    # 再改其中一项，另一项保留
    rows2 = stamp_presets.preset_overlay_rows("养老缴费明细",
                                             saved_images=merged["pension"])
    rows2[1]["image"] = "D:/new_company/new_seal_v2.png"
    stamp_presets.remember_preset_images(
        settings, rows2, [{"preset_key": r["preset_key"], "preset_role": r["preset_role"]} for r in rows2])
    assert settings["stamp_presets"]["pension"]["stamp"] == "D:/new_company/new_seal_v2.png"
    assert settings["stamp_presets"]["pension"]["qr"] == custom["qr"]

    with pytest.raises(ValueError):
        stamp_presets.preset_key_for_label("不存在的险种")


def test_stamp_pdf_with_injury_preset_on_sample(tmp_path):
    sample = Path("D:/Projects/work1224/out/review_meta_by_ins_172008/export_out/工伤缴费明细_202605.pdf")
    if not sample.is_file():
        pytest.skip("样张 PDF 不在本机")
    rows = stamp_presets.preset_overlay_rows("工伤缴费明细")
    dest = tmp_path / "stamped.pdf"
    pages = pdf_stamp.stamp_pdf(sample, dest, rows)
    assert pages >= 1 and dest.is_file() and dest.stat().st_size > 0


def test_builtin_default_image_never_overwrites_saved_custom_image():
    settings = {}
    stamp_presets.save_preset_role_image(settings, "养老", "stamp", "D:/co/new_stamp.png")
    # 勾选了「本次套用强制用内置图」生成行后保存设置，不能把自定义记忆覆盖成内置图
    builtin_rows = stamp_presets.preset_overlay_rows("pension", use_default_images=True)
    cfgs = [{"image": r["image"], "preset_key": r["preset_key"], "preset_role": r["preset_role"]}
            for r in builtin_rows]
    stamp_presets.remember_preset_images(settings, cfgs, builtin_rows)
    assert stamp_presets.saved_images_for(settings, "养老")["stamp"] == "D:/co/new_stamp.png"
    # 清空自定义即恢复内置
    stamp_presets.save_preset_role_image(settings, "pension", "stamp", "")
    assert "stamp" not in stamp_presets.saved_images_for(settings, "pension")


def test_role_image_picker_changes_only_matching_row(monkeypatch):
    import tkinter as tk
    from excel_entry import app as app_module
    from excel_entry.app import App

    try:
        root = tk.Tk()
        root.withdraw()
    except tk.TclError:
        pytest.skip("无显示环境，跳过 Tk 测试")

    store = {"stamp_presets": {}}
    monkeypatch.setattr(app_module, "load_settings", lambda: store)
    monkeypatch.setattr(app_module, "save_settings", lambda s: None)

    fake = type("FakeApp", (), {
        "stamp_overlays": [],
        "schedule_stamp_preview": lambda self: None,
        "save_stamp_settings": lambda self: None,
    })()
    fake.status = tk.StringVar()
    # 先用养老预设建 2 行，再模拟手动改过坐标（确保换图不动坐标）
    for cfg in stamp_presets.preset_overlay_rows("pension"):
        fake_row = {k: tk.StringVar(value=str(v)) for k, v in cfg.items() if k in ("image", "x", "y", "width", "height", "page")}
        fake_row["preset_key"], fake_row["preset_role"] = cfg["preset_key"], cfg["preset_role"]
        fake.stamp_overlays.append(fake_row)

    seal_spec = next(s for s in stamp_presets.preset_item_specs("pension") if s["role"] == "stamp")
    qr_var = tk.StringVar(value=fake.stamp_overlays[0]["image"].get())
    monkeypatch.setattr(app_module.filedialog, "askopenfilename", lambda **kw: "D:/new_co/stamp_only.png")
    App.choose_stamp_preset_role_image(fake, "pension", seal_spec, qr_var)

    # 只有公章行图片变了，二维码行完全没动；两行坐标都没动
    assert fake.stamp_overlays[0]["image"].get().endswith("养老工伤二维码.png")
    assert fake.stamp_overlays[1]["image"].get() == "D:\\new_co\\stamp_only.png" or \
        fake.stamp_overlays[1]["image"].get().endswith("stamp_only.png")
    assert fake.stamp_overlays[1]["x"].get() == "222.21"
    assert fake.stamp_overlays[1]["y"].get() == "30.18"
    assert store["stamp_presets"]["pension"]["stamp"].endswith("stamp_only.png")
    root.destroy()


def test_blank_preview_uses_landscape_a4_so_pension_seal_is_visible():
    """空白预览用横版 A4：养老预设 X≈222mm 的公章应落在示意纸内可见。"""
    pension = stamp_presets.preset_overlay_rows("pension")
    img = pdf_stamp.render_preview(None, pension, max_width=900, max_height=640, page_number=1)
    assert img.width > img.height  # 横版
    x_ratio = 222.21 / 297.0
    y_ratio = 30.18 / 210.0
    region = img.crop((int(img.width * x_ratio), int(img.height * y_ratio),
                       int(img.width * (x_ratio + 0.1)), int(img.height * (y_ratio + 0.2)))).convert("RGB")
    non_white = sum(1 for r, g, b in region.getdata() if r < 245 or g < 245 or b < 245)
    assert non_white > 50
