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


def test_lite_ui_navigation_and_coordinate_input(tmp_path):
    # 同一进程只创建一个 App，避免销毁默认 Tcl 解释器后触发图片缓存失效
    app = App()
    try:
        app.update_idletasks()
        # 顶栏只保留「批量做单」与「工具箱」两个一级入口，默认落在「批量做单 · 银行回单/流水」
        assert set(app.page_labels.keys()) == {"work", "tools"}
        assert app.current_page == "work"
        assert app.work_mode == "receipt"
        assert app.work_tab.winfo_manager() == "pack"
        assert app.fill_tab.winfo_manager() == "pack"
        assert app.batch_detail_tab.winfo_manager() == ""
        assert app.convert_tab.winfo_manager() == ""

        # 旧入口若尝试跳转 convert，自动回落到批量做单页
        app.switch_page("convert")
        assert app.current_page == "work"
        assert app.batch_template_box.get() == app.batch_template_choice.get() != ""
        app.switch_page("stamp")
        app.update()
        assert app.current_page == "tools"
        assert app.stamp_tab.winfo_ismapped()
        assert app.stamp_preset_box.get() == "养老保险"
        # 非批量做单页隐藏存档按钮与模板设置按钮
        assert app.progress_button.winfo_manager() == ""
        assert app.work_settings_button.winfo_manager() == ""

        # 旧键 batch 映射到批量做单里的社保缴费明细模式
        app.switch_page("batch")
        app.update()
        assert app.current_page == "work" and app.work_mode == "detail"
        assert app.batch_detail_tab.winfo_manager() == "pack"
        assert app.fill_tab.winfo_manager() == ""

        # 切换险种下拉立即自动套用位置与图片，无需再手动点「套用预设」也不弹模态框
        app.stamp_preset_choice.set("生育保险")
        app.stamp_preset_box.event_generate("<<ComboboxSelected>>")
        app.update()
        assert len(app.stamp_overlays) == 1
        assert app.stamp_overlays[0]["preset_role"] == "stamp"
        assert float(app.stamp_overlays[0]["x"].get()) > 190
        assert app.stamp_overlays[0]["label_var"].get() == "公章"

        # 手动改了坐标后「恢复默认位置」只还原位置、保留当前图片
        app.stamp_overlays[0]["x"].set("123.45")
        custom_seal = str(tmp_path / "custom_seal.png")
        app.stamp_overlays[0]["image"].set(custom_seal)
        app.reset_stamp_positions()
        assert float(app.stamp_overlays[0]["x"].get()) == 194.03
        assert app.stamp_overlays[0]["image"].get() == custom_seal

        # 界面操作触发的自动保存只写入隔离的临时配置，不污染真实 settings.json
        from excel_entry.runtime import load_settings
        assert load_settings()["stamp_presets"]["maternity"]["stamp"] == custom_seal

        # 坐标框中文句号/全角数字实时净化，不吞正在输入的小数点
        row = app.stamp_overlays[0]
        row["x"].set("30。")
        assert row["x"].get() == "30."
        row["x"].set("３０.５")
        assert row["x"].get() == "30.5"
        row["page"].set("２")
        assert row["page"].get() == "2"

        # 回单导出功能完整保留在「批量做单 · 银行回单/流水」模式下，默认模板为回单类
        app.switch_page("fill")
        assert app.current_page == "work" and app.work_mode == "receipt"
        assert app.progress_button.winfo_manager() == "pack"
        assert app.work_settings_button.winfo_manager() == "pack"
        tpl_idx = app.current_template()
        assert tpl_idx is not None and app.templates[tpl_idx][0].get("kind") == "receipt"
        assert "回单" in app.empty_template_kind.get()
        assert app.work_export_button.winfo_exists()
        assert app.work_export_button.itemcget(app.work_export_button._text_id, "text") == "批量导出…"

        # 隐藏的旧 convert 页仍可供底层存档恢复写入 page_tree
        assert app.page_tree.winfo_exists()
        assert app.convert_tab.winfo_manager() == ""
    finally:
        app.destroy()
