"""统一工作台、客户方案分流、单实例与本机模板备份的测试。"""
from __future__ import annotations

import json
import os
from pathlib import Path
from types import SimpleNamespace

from excel_entry.domain import Record, Value


def test_workbench_app_integration_in_subprocess(tmp_path):
    """真实 App() 集成测试放到独立子进程：避免同进程二次创建 Tk 根窗口导致图片缓存失效，
    同时 LOCALAPPDATA 与备份目录都指向 tmp_path，可安全验证字段对应保存后自动同步备份。"""
    import subprocess
    import sys

    local_appdata = tmp_path / "local_appdata"
    backup_dir = tmp_path / "模板备份"
    env = dict(os.environ)
    env["LOCALAPPDATA"] = str(local_appdata)
    env["EXCEL_ENTRY_TEMPLATE_BACKUP_DIR"] = str(backup_dir)

    script = r'''
import json
from pathlib import Path
from excel_entry.app import App
from excel_entry.domain import save_json
import os

app = App()
try:
    app.update_idletasks()
    backup_root = Path(os.environ["EXCEL_ENTRY_TEMPLATE_BACKUP_DIR"])
    manifest_path = backup_root / "manifest.json"
    assert manifest_path.is_file(), "启动后应自动生成备份清单"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    assert manifest["template_count"] >= 12
    assert manifest["company_counts"]["招商银行"] == 6
    assert (backup_root / "备份说明.txt").is_file()

    for entry in manifest["templates"]:
        jf = backup_root / entry["json"]
        assert jf.is_file(), jf
        cfg = json.loads(jf.read_text(encoding="utf-8"))
        if cfg.get("pdf", {}).get("background"):
            assert (jf.parent / cfg["pdf"]["background"]).is_file(), cfg["pdf"]["background"]
        if cfg.get("workbook"):
            assert (jf.parent / cfg["workbook"]).is_file(), cfg["workbook"]

    # 模拟界面保存字段对应后触发 reload_templates，备份自动同步新 mappings
    idx = next(i for i, (c, _p) in enumerate(app.templates) if c["name"] == "招行-汇入汇款")
    path = app.template_paths[idx]
    data = json.loads(path.read_text(encoding="utf-8"))
    data["mappings"]["摘要"] = "银行附言列"
    save_json(path, data)
    app.reload_templates()
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    entry = next(e for e in manifest["templates"] if e["name"] == "招行-汇入汇款")
    backed = json.loads((backup_root / entry["json"]).read_text(encoding="utf-8"))
    assert backed["mappings"]["摘要"] == "银行附言列", "备份未同步最新字段对应"

    # 客户方案切换与界面模式联动
    app.work_company_var.set("招商银行")
    app.on_work_company_change()
    assert app.work_mode == "receipt"
    cur = app.templates[app.current_template()][0]
    assert cur.get("company") == "招商银行"
    assert app.bank_auto_route.get() is True

    app.work_company_var.set("社保缴费")
    app.on_work_company_change()
    assert app.work_mode == "detail"
    assert app.batch_detail_tab.winfo_manager() == "pack"
    assert app.fill_tab.winfo_manager() == ""

    called = []
    app.run_batch_export = lambda: called.append("detail")
    app.export_batch = lambda: called.append("receipt")
    app.run_work_export()
    app.work_mode = "receipt"
    app.run_work_export()
    assert called == ["detail", "receipt"]

    app.switch_page("tools")
    app.update()
    assert app.current_page == "tools"
    app.select_tool("stamp")
    assert app.stamp_tab.winfo_manager() == "pack"
finally:
    app.destroy()
print("SUBPROCESS_OK")
'''
    proc = subprocess.run([sys.executable, "-c", script], env=env,
                          capture_output=True, text=True, timeout=90)
    assert proc.returncode == 0, f"{proc.stdout}\n{proc.stderr}"
    assert "SUBPROCESS_OK" in proc.stdout


def test_cross_company_routing_isolation_and_custom_rules():
    from excel_entry.pdf_template import bank_route_template_name

    def cfg(name, company, keywords, prio=50):
        return {
            "name": name, "company": company, "kind": "receipt", "engine": "pdf",
            "routing": [{"priority": prio, "any": keywords}],
        }

    templates = [
        cfg("甲-汇入", "甲银行", ["汇入"], 50),
        cfg("乙-汇入", "乙银行", ["汇入"], 50),
        cfg("乙-贴现", "乙银行", ["贴现", "票据贴现"], 80),
    ]
    rec = Record(fields={"业务类型": Value(text="票据贴现汇入")})
    # 不指定公司时会选优先级更高的乙-贴现（80 > 50）；指定甲银行则绝不串到乙银行模板
    assert bank_route_template_name(rec, templates, company="甲银行") == "甲-汇入"
    assert bank_route_template_name(rec, templates, company="乙银行") == "乙-贴现"
    # 不在路由规则里的业务返回空（不乱套模板）
    other = Record(fields={"业务类型": Value(text="发工资")})
    assert bank_route_template_name(other, templates, company="乙银行") == ""


def test_field_aliases_from_template_json_override():
    from excel_entry.pdf_template import validate_pdf_record

    cfg, _ = None, None
    from pathlib import Path
    p = Path("templates/招行-汇入汇款.json")
    cfg = json.loads(p.read_text(encoding="utf-8"))
    cfg["field_aliases"] = dict(cfg.get("field_aliases") or {})
    cfg["field_aliases"]["交易日期"] = ["客户专用日期列"]
    rec = Record(fields={
        "客户专用日期列": Value(text="2026-12-29"),
        "交易金额": Value(text="5200"),
        "付款人户名": Value(text="付款单位"),
    })
    direction, values, issues = validate_pdf_record(rec, cfg, {"本方户名": "本公司", "本方账号": "1"})
    assert direction == "汇入" and not issues, issues
    assert values["交易日期"] == "2026年12月29日"


def test_single_instance_lock_and_activate_logic(monkeypatch):
    from excel_entry import single_instance

    # 非 Windows 或显式允许多开环境变量下直接放行
    monkeypatch.setenv("EXCEL_ENTRY_ALLOW_MULTI_INSTANCE", "1")
    assert single_instance.acquire_single_instance() is True

    # 模拟 Windows 已存在互斥体：应关闭新句柄、找到已有窗口并返回 False
    monkeypatch.delenv("EXCEL_ENTRY_ALLOW_MULTI_INSTANCE", raising=False)
    monkeypatch.setattr(single_instance.os, "name", "nt")

    class FakeKernel32:
        def CreateMutexW(self, *args):
            return 12345

        def CloseHandle(self, handle):
            assert handle == 12345

    fake_kernel = FakeKernel32()
    monkeypatch.setattr(single_instance.ctypes, "WinDLL", lambda *a, **kw: fake_kernel)
    monkeypatch.setattr(single_instance.ctypes, "get_last_error", lambda: single_instance.ERROR_ALREADY_EXISTS)
    activated = []
    monkeypatch.setattr(single_instance, "_find_existing_window", lambda: 777)
    monkeypatch.setattr(single_instance, "_activate_existing_window", lambda hwnd: activated.append(hwnd))
    # CreateMutexW 是绑定方法，无需调整参数
    assert single_instance.acquire_single_instance() is False
    assert activated == [777]
