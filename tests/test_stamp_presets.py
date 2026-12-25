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
