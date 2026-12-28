from excel_entry.app import App, normalize_numeric_text


def test_normalize_numeric_text_accepts_fullwidth_and_chinese_dot():
    assert normalize_numeric_text("30。18") == "30.18"
    assert normalize_numeric_text("３０．５") == "30.5"
    assert normalize_numeric_text("30.") == "30."  # 正在输入小数部分时不能吞掉小数点
    assert normalize_numeric_text(".") == "."
    assert normalize_numeric_text("12。5") == "12.5"
    assert normalize_numeric_text("3。0.1") == "3.01"
    assert normalize_numeric_text("１２。８", decimal=False) == "12"
    assert normalize_numeric_text("12.8", decimal=False) == "12"


def test_lite_ui_navigation_and_coordinate_input():
    # 同一进程只创建一个 App，避免销毁默认 Tcl 解释器后触发图片缓存失效
    app = App()
    try:
        app.update_idletasks()
        # 精简版去掉「图片 / PDF 提取」导航，默认落在「缴费明细批量」
        assert set(app.page_labels.keys()) == {"batch", "stamp", "fill"}
        assert app.current_page == "batch"
        assert app.batch_detail_tab.winfo_manager() == "pack"
        assert app.convert_tab.winfo_manager() == ""

        # 旧入口若尝试跳转 convert，自动回落到批量页；隐藏容器里的下拉框文字必须正常显示
        app.switch_page("convert")
        assert app.current_page == "batch"
        assert app.batch_template_box.get() == app.batch_template_choice.get() != ""
        app.switch_page("stamp")
        assert app.stamp_preset_box.get() == "养老缴费明细"

        # 坐标框中文句号/全角数字实时净化，不吞正在输入的小数点
        row = app.stamp_overlays[0]
        row["x"].set("30。")
        assert row["x"].get() == "30."
        row["x"].set("３０.５")
        assert row["x"].get() == "30.5"
        row["page"].set("２")
        assert row["page"].get() == "2"

        # 回单批量导出功能完整保留在「回单模板填写」页
        app.switch_page("fill")
        assert app.current_page == "fill"
        assert app.export_button.winfo_exists()
        assert app.export_button.itemcget(app.export_button._text_id, "text") == "批量导出…"

        # 隐藏的旧 convert 页仍可供底层存档恢复写入 page_tree
        assert app.page_tree.winfo_exists()
        assert app.convert_tab.winfo_manager() == ""
    finally:
        app.destroy()
