"""招行 PDF 原稿坐标模板与按公司/类型分类树的测试。"""
from __future__ import annotations

import json
from pathlib import Path

import pytest
import pymupdf as fitz

from excel_entry.app import (persist_bundled_template, template_category, template_company,
                             template_group_tree, template_kind_hint)
from excel_entry.domain import Record, Value
from excel_entry.pdf_template import (is_pdf_template, render_pdf_statement, validate_pdf_record)
from excel_entry.workbooks import export_record, load_template, validate_record

ROOT = Path(__file__).resolve().parents[1]
TPL_DIR = ROOT / "templates"

CMB_JSONS = [
    "招行-汇入汇款.json",
    "招行-网银互联汇入.json",
    "招行-支付出账.json",
    "招行-活期结息.json",
    "招行-实时代付收款.json",
    "招行-账务明细清单.json",
]


def _load(name):
    return load_template(TPL_DIR / name)


def _sample_receipt_record(direction="汇入"):
    common_party = {"户名": "北京德风新征程科技股份有限公司", "账号": "110937947110401",
                   "开户行": "招商银行北京分行北京朝外大街支行"}
    other_party = {"户名": "航天正通汇智（北京）科技股份有限公司", "账号": "137361516010000265",
                   "开户行": "广发银行股份有限公司北京丽泽商务区支行"}
    data = {
        "交易日期": "2026年11月26日",
        "业务编号": "71C087KX00000A026747",
        "交易流水": "C5147KY000GJ6WZ",
        "交易摘要": "采购款",
        "回单编号": "471B9C0214215",
        "本方户名": common_party["户名"], "本方账号": common_party["账号"], "本方开户行": common_party["开户行"],
        "对方户名": other_party["户名"], "对方账号": other_party["账号"], "对方开户行": other_party["开户行"],
    }
    if direction == "汇入":
        data["转入金额"] = "819000"
    else:
        data["转出金额"] = "700000"
    return Record({k: Value(str(v)) for k, v in data.items()})


def test_six_cmb_templates_load_and_background_has_no_seal():
    assert len(CMB_JSONS) == 6
    for name in CMB_JSONS:
        cfg, bg_path = _load(name)
        assert is_pdf_template(cfg)
        assert template_company(cfg) == "招商银行"
        assert Path(bg_path).is_file()
        doc = fitz.open(bg_path)
        try:
            assert len(doc) == 1
            # 去除红章后：回单只剩 1 张 Logo/粉色线底图（原稿有 2 张：底图+红章）；对账单底图 0 张图片（纯矢量）
            imgs = doc[0].get_images(full=True)
            if cfg["kind"] == "receipt":
                assert len(imgs) == 1
            else:
                assert len(imgs) == 0
            # 底版不含样本账号与印章验证码文字
            text = doc[0].get_text("text")
            assert "110937947110401" not in text
            assert "北京德风新征程" not in text
            assert "HPRC337T" not in text
        finally:
            doc.close()


@pytest.mark.parametrize("json_name", CMB_JSONS[:5])
def test_five_receipts_render_pdf_exact_position_and_fontsize(json_name, tmp_path):
    cfg, bg_path = _load(json_name)
    direction = cfg["pdf"]["default_direction"] or "汇入"
    rec = _sample_receipt_record(direction)
    common = {"本方户名": rec.text("本方户名"), "本方账号": rec.text("本方账号"), "本方开户行": rec.text("本方开户行")}
    d, values, issues = validate_record(rec, cfg, common)
    assert issues == []
    # 经统一入口 export_record 导出（直接产出 PDF，不走 Excel/WPS）
    out_pdf = export_record(rec, cfg, bg_path, tmp_path, common, 1, pattern="{序号:03d}_测试")
    assert out_pdf.suffix == ".pdf" and out_pdf.is_file()

    doc = fitz.open(out_pdf)
    try:
        page = doc[0]
        assert round(page.rect.width, 1) == 595.0 and round(page.rect.height, 1) == 842.0
        spans = [s for b in page.get_text("dict")["blocks"] for l in b.get("lines", []) for s in l["spans"] if s["text"].strip()]
        # 校验每个非空数值字段落在配置坐标原点上（左对齐字段误差 < 0.2pt），字号与配置一致
        positions = cfg["pdf"]["positions"]
        for field, spec in positions.items():
            expected_text = values.get(field, "")
            if not expected_text or field in ("印章验证码",):
                continue
            if spec.get("align", "left") != "left":
                continue
            hit = [s for s in spans if s["text"].strip() == expected_text.strip() and abs(s["origin"][0] - spec["x"]) < 0.25]
            assert hit, f"{json_name} 未在原 x 坐标找到字段 {field}={expected_text}（x={spec['x']}）"
            assert abs(hit[0]["origin"][1] - spec["y"]) < 0.25
            assert abs(hit[0]["size"] - spec["size"]) < 0.35  # 未超长时不缩字号（容差兼容 PyMuPDF 报告精度）
    finally:
        doc.close()


def test_receipt_amount_uppercase_and_lower_format():
    cfg, bg_path = _load("招行-汇入汇款.json")
    rec = _sample_receipt_record("汇入")
    _d, values, issues = validate_pdf_record(rec, cfg, {})
    assert issues == []
    assert values["交易金额小写"] == "CNY819,000.00"
    assert values["交易金额大写"] == "人民币捌拾壹万玖仟元整"


def test_statement_pagination_balance_and_footer_shift(tmp_path):
    cfg, bg_path = _load("招行-账务明细清单.json")
    records = []
    bal = 1000000.00
    for i in range(35):  # 35 笔 -> 2 页（30 + 5）
        amt = -1000.00 if i % 2 == 0 else 500.00
        bal += amt
        records.append(Record({
            "交易日期": Value(f"202611{2 + (i // 15):02d}"),
            "业务类型": Value("对公转账出" if amt < 0 else "汇入汇款"),
            "票据号": Value(str(5504241651 + i)),
            "摘要": Value("项目采购款"),
            "借方/贷方金额": Value(f"{amt:,.2f}"),
            "余额": Value(f"{bal:,.2f}"),
            "对手户名": Value("北京通利顺科技发展有限公司"),
        }))
    common = {"本方开户行": "北京朝外大街支行", "本方账号": "110937947110401", "本方户名": "北京德风新征程科技股份有限公司"}
    out_pdf = tmp_path / "statement.pdf"
    path, summary = render_pdf_statement(records, cfg, bg_path, common, out_pdf)
    assert summary["pages"] == 2 and summary["rows"] == 35

    doc = fitz.open(path)
    try:
        assert len(doc) == 2
        # 标题应为红色
        title_spans = [s for b in doc[0].get_text("dict")["blocks"] for l in b.get("lines", []) for s in l["spans"]
                       if s["text"] == "账务明细清单"]
        assert title_spans and title_spans[0]["color"] == 16711680

        # 日期不能折行：第 1 页应能直接检索到完整日期 20261102
        page1_text = doc[0].get_text("text")
        assert "20261102" in page1_text
        # 期间按自然月范围
        assert "20261101 20261130" in page1_text.replace("\n", "") or "20261101" in page1_text

        # 第 2 页只有 5 行，页脚「第2页/共2页」应整体上移（y 基线 < 满页的 716.5）
        footer2 = [s for b in doc[1].get_text("dict")["blocks"] for l in b.get("lines", []) for s in l["spans"]
                   if "第2页/共2页" in s["text"]]
        assert footer2 and footer2[0]["origin"][1] < 600

        # 第 2 页上页余额 = 第 1 页最后一笔后的余额；期末余额 = 全部最后一笔余额
        bal_after_30 = 1000000.00 + sum(-1000.0 if i % 2 == 0 else 500.0 for i in range(30))
        page2_spans_text = doc[1].get_text("text")
        assert f"{bal_after_30:,.2f}" in page2_spans_text
        assert summary["end_balance"] in doc[0].get_text("text")
    finally:
        doc.close()


def test_template_group_tree_company_and_type_and_search():
    # 构造 2 招行回单 + 1 招行对账单 + 2 既有模板 的最小数据集
    templates = [
        ({"name": "招行-汇入汇款", "kind": "receipt", "company": "招商银行"}, Path("a.json")),
        ({"name": "招行-支付出账", "kind": "receipt", "company": "招商银行"}, Path("b.json")),
        ({"name": "招行-账务明细清单", "kind": "statement", "company": "招商银行"}, Path("c.json")),
        ({"name": "回单-汇入", "kind": "receipt", "direction": "汇入"}, Path("d.json")),
        ({"name": "养老缴费明细", "kind": "detail"}, Path("e.json")),
    ]
    by_company = template_group_tree(templates, "company")
    labels = [g["label"] for g in by_company]
    assert labels[0] == "招商银行"
    cmb = by_company[0]
    sub_map = {c["label"]: c["indices"] for c in cmb["children"]}
    assert sub_map["回单凭证"] == [0, 1]
    assert sub_map["银行对账单"] == [2]

    by_type = template_group_tree(templates, "type")
    tlabels = {g["label"] for g in by_type}
    assert tlabels == {"回单凭证", "银行对账单", "缴费明细表"}

    searched = template_group_tree(templates, "company", keyword="支付")
    assert len(searched) == 1 and searched[0]["label"] == "招商银行"
    assert len(searched[0]["children"]) == 1
    assert searched[0]["children"][0]["indices"] == [1]

    # 模板类型提示
    assert template_kind_hint(templates, "招行-账务明细清单") == "（银行对账单模板）"
    assert template_kind_hint(templates, "招行-汇入汇款") == "（回单凭证模板）"


def test_bundled_pdf_template_persistence_copies_bg_and_preserves_user_mapping(tmp_path):
    src_json = TPL_DIR / "招行-汇入汇款.json"
    user_root = tmp_path / "user_templates"
    target1 = persist_bundled_template(src_json, user_root)
    cfg1, bg1 = load_template(target1)
    assert Path(bg1).is_file() and Path(bg1).is_relative_to(target1.parent)

    # 模拟用户在界面里改了映射后再次启动（内置文件未变）不应覆盖用户修改
    cfg1["mappings"]["交易摘要"] = "自定义摘要列"
    target1.write_text(json.dumps(cfg1, ensure_ascii=False, indent=2), encoding="utf-8")
    target2 = persist_bundled_template(src_json, user_root)
    cfg2, _ = load_template(target2)
    assert cfg2["mappings"]["交易摘要"] == "自定义摘要列"


def test_config_for_pdf_template_does_not_auto_swap_direction():
    from excel_entry.app import App
    from types import SimpleNamespace
    cfg_in, bg_in = _load("招行-汇入汇款.json")
    cfg_out, bg_out = _load("招行-支付出账.json")
    fake_self = SimpleNamespace(
        templates=[(cfg_in, bg_in), (cfg_out, bg_out)],
        template_index=0,  # 当前选中「招行-汇入汇款」（direction 为空）
        common={"本方户名": "甲公司", "本方账号": "123", "本方开户行": "行"},
        records=[],
    )
    fake_self.current_template = lambda: App.current_template(fake_self)
    rec = _sample_receipt_record("汇出")  # 记录是汇出方向
    chosen, _path = App.config_for(fake_self, rec)
    # 用户显式选择的 PDF 模板不被自动换成另一张（与 direction 指定的模板区分）
    assert chosen is cfg_in


def _pdf_bank_configs():
    names = ["招行-汇入汇款", "招行-网银互联汇入", "招行-支付出账", "招行-活期结息",
             "招行-实时代付收款", "招行-账务明细清单"]
    out = []
    for n in names:
        cfg, bg = _load(n + ".json")
        out.append((cfg, bg))
    return out


def _rec(fields: dict):
    from excel_entry.domain import Record, Value
    return Record(fields={k: Value(text=str(v)) for k, v in fields.items()})


def test_bank_route_template_name_rules():
    from excel_entry.pdf_template import bank_route_template_name
    cfgs = [c for c, _ in _pdf_bank_configs()]
    assert bank_route_template_name(_rec({"业务类型": "汇入汇款", "交易金额": "1000.00"}), cfgs) == "招行-汇入汇款"
    assert bank_route_template_name(_rec({"业务类型": "汇入汇款", "摘要": "网银互联汇入"}), cfgs) == "招行-网银互联汇入"
    assert bank_route_template_name(_rec({"业务类型": "对公转账出", "交易金额": "-500.00"}), cfgs) == "招行-支付出账"
    assert bank_route_template_name(_rec({"业务类型": "实时代付", "交易金额": "83700.00"}), cfgs) == "招行-实时代付收款"
    assert bank_route_template_name(_rec({"业务类型": "结息", "利息": "123.45"}), cfgs) == "招行-活期结息"
    # 非 PDF 模板列表不参与分流
    assert bank_route_template_name(_rec({"业务类型": "结息"}), [{"engine": "excel", "kind": "receipt", "name": "普通汇入"}]) == ""


def test_config_for_manual_override_and_auto_route():
    from excel_entry.app import App
    from types import SimpleNamespace
    pairs = _pdf_bank_configs()
    idx_in = next(i for i, (c, _p) in enumerate(pairs) if c["name"] == "招行-汇入汇款")
    rec_out = _rec({"业务类型": "对公转账出", "交易金额": "-700.00"})
    fake = SimpleNamespace(
        templates=pairs,
        template_index=idx_in,
        common={"本方户名": "甲公司", "本方账号": "123", "本方开户行": "行"},
        records=[rec_out],
        record_templates={},
        bank_auto_route=SimpleNamespace(get=lambda: True),
    )
    fake.current_template = lambda: App.current_template(fake)
    # 开启自动分流：当前虽选「汇入汇款」，汇出记录自动落到「支付出账」
    assert App.config_for(fake, rec_out)[0]["name"] == "招行-支付出账"
    # 手动指定优先于自动分流
    fake.record_templates[rec_out.id] = "招行-活期结息"
    assert App.config_for(fake, rec_out)[0]["name"] == "招行-活期结息"
    # 关闭自动分流后未指定记录回到当前选中模板
    fake.record_templates.clear()
    fake.bank_auto_route = SimpleNamespace(get=lambda: False)
    assert App.config_for(fake, rec_out)[0]["name"] == "招行-汇入汇款"


def test_pdf_mapping_override_and_alias_fallback():
    from excel_entry.pdf_template import validate_pdf_record, _resolve_source
    cfg, _bg = _load("招行-汇入汇款.json")
    cfg["mappings"] = dict(cfg["mappings"])
    # 模拟字段对应弹窗把「收款人」改指到自定义列，把「对方户名」映射保持对手户名兜底
    cfg["mappings"]["收款人"] = "实际收款名称"
    rec = _rec({
        "交易日期": "2026-11-26", "交易金额": "1000",
        "对手户名": "对手别名公司", "实际收款名称": "自定义收款人",
        "付款人户名": "付款方公司",
    })
    direction, values, issues = validate_pdf_record(rec, cfg, {"本方户名": "本方甲公司", "本方账号": "1"})
    assert direction == "汇入" and not issues, issues
    assert values["交易金额小写"] == "CNY1,000.00"
    # spec 里默认 source=收款人户名，被字段对应 mappings 覆盖后取「实际收款名称」列
    assert values["收款人"] == "自定义收款人"
    # _resolve_source 在 values 里同名键为空字符串时仍回退到源列别名查找
    assert _resolve_source("对方户名", {"对方户名": ""}, {}, rec) == "对手别名公司"


def test_read_bank_excel_files_multi_and_dedup(tmp_path):
    import openpyxl
    from excel_entry.app import read_bank_excel_files
    p1 = tmp_path / "流水A.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.append(["招商银行流水明细"])  # 第1行标题，表头在第2行
    ws.append(["交易日期", "业务类型", "交易金额", "对手户名"])
    ws.append(["2026-11-01", "汇入汇款", 1200, "甲客户"])
    ws.append(["2026-11-02", "对公转账出", -800, "乙供应商"])
    wb.save(p1)

    p2 = tmp_path / "流水B.xlsx"
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.append(["交易日期", "交易类型", "发生额", "对方名称"])  # 表头直接第1行
    ws2.append(["2026-11-03", "结息", 35.5, ""])
    wb2.save(p2)

    recs, keys, stats, errors, dup = read_bank_excel_files([p1, p2])
    assert len(recs) == 3 and not errors and dup == 0
    assert len(keys) == 2
    assert sum(s[1] for s in stats) == 3
    # 再次导入相同范围时按 already_keys 去重
    recs2, keys2, stats2, errors2, dup2 = read_bank_excel_files([p1, p2], already_keys=keys)
    assert not recs2 and dup2 == 2 and not errors2

    # 坏文件不影响其他文件导入
    bad = tmp_path / "坏文件.xlsx"
    bad.write_bytes(b"not an excel")
    recs3, _k3, _s3, errors3, _d3 = read_bank_excel_files([p1, bad], already_keys=set())
    assert len(recs3) == 2 and len(errors3) == 1 and errors3[0][0] == "坏文件.xlsx"


def test_record_status_output_override_allows_new_pdf_template():
    from excel_entry.app import record_status
    rec = _rec({"交易日期": "2026-11-01"})
    rec.output = r"C:/out/招行-账务明细清单.pdf"
    assert record_status(rec, [], True)[0] == "已导出"
    assert record_status(rec, [], True, output_override="")[0] == "可导出"


def _pdf_bank_configs():
    names = ["招行-汇入汇款", "招行-网银互联汇入", "招行-支付出账", "招行-活期结息",
             "招行-实时代付收款", "招行-账务明细清单"]
    out = []
    for n in names:
        cfg, bg = _load(n + ".json")
        out.append((cfg, bg))
    return out


def _rec(fields: dict):
    from excel_entry.domain import Record, Value
    return Record(fields={k: Value(text=str(v)) for k, v in fields.items()})


def test_bank_route_template_name_rules():
    from excel_entry.pdf_template import bank_route_template_name
    cfgs = [c for c, _ in _pdf_bank_configs()]
    assert bank_route_template_name(_rec({"业务类型": "汇入汇款", "交易金额": "1000.00"}), cfgs) == "招行-汇入汇款"
    assert bank_route_template_name(_rec({"业务类型": "汇入汇款", "摘要": "网银互联汇入"}), cfgs) == "招行-网银互联汇入"
    assert bank_route_template_name(_rec({"业务类型": "对公转账出", "交易金额": "-500.00"}), cfgs) == "招行-支付出账"
    assert bank_route_template_name(_rec({"业务类型": "实时代付", "交易金额": "83700.00"}), cfgs) == "招行-实时代付收款"
    assert bank_route_template_name(_rec({"业务类型": "结息", "利息": "123.45"}), cfgs) == "招行-活期结息"
    # 非 PDF 模板列表不参与分流
    assert bank_route_template_name(_rec({"业务类型": "结息"}), [{"engine": "excel", "kind": "receipt", "name": "普通汇入"}]) == ""


def test_config_for_manual_override_and_auto_route():
    from excel_entry.app import App
    from types import SimpleNamespace
    pairs = _pdf_bank_configs()
    idx_in = next(i for i, (c, _p) in enumerate(pairs) if c["name"] == "招行-汇入汇款")
    rec_out = _rec({"业务类型": "对公转账出", "交易金额": "-700.00"})
    fake = SimpleNamespace(
        templates=pairs,
        template_index=idx_in,
        common={"本方户名": "甲公司", "本方账号": "123", "本方开户行": "行"},
        records=[rec_out],
        record_templates={},
        bank_auto_route=SimpleNamespace(get=lambda: True),
    )
    fake.current_template = lambda: App.current_template(fake)
    # 开启自动分流：当前虽选「汇入汇款」，汇出记录自动落到「支付出账」
    assert App.config_for(fake, rec_out)[0]["name"] == "招行-支付出账"
    # 手动指定优先于自动分流
    fake.record_templates[rec_out.id] = "招行-活期结息"
    assert App.config_for(fake, rec_out)[0]["name"] == "招行-活期结息"
    # 关闭自动分流后未指定记录回到当前选中模板
    fake.record_templates.clear()
    fake.bank_auto_route = SimpleNamespace(get=lambda: False)
    assert App.config_for(fake, rec_out)[0]["name"] == "招行-汇入汇款"


def test_pdf_mapping_override_and_alias_fallback():
    from excel_entry.pdf_template import validate_pdf_record, _resolve_source
    cfg, _bg = _load("招行-汇入汇款.json")
    cfg["mappings"] = dict(cfg["mappings"])
    # 模拟字段对应弹窗把「收款人」改指到自定义列，把「对方户名」映射保持对手户名兜底
    cfg["mappings"]["收款人"] = "实际收款名称"
    rec = _rec({
        "交易日期": "2026-11-26", "交易金额": "1000",
        "对手户名": "对手别名公司", "实际收款名称": "自定义收款人",
        "付款人户名": "付款方公司",
    })
    direction, values, issues = validate_pdf_record(rec, cfg, {"本方户名": "本方甲公司", "本方账号": "1"})
    assert direction == "汇入" and not issues, issues
    assert values["交易金额小写"] == "CNY1,000.00"
    # spec 里默认 source=收款人户名，被字段对应 mappings 覆盖后取「实际收款名称」列
    assert values["收款人"] == "自定义收款人"
    # _resolve_source 在 values 里同名键为空字符串时仍回退到源列别名查找
    assert _resolve_source("对方户名", {"对方户名": ""}, {}, rec) == "对手别名公司"


def test_read_bank_excel_files_multi_and_dedup(tmp_path):
    import openpyxl
    from excel_entry.app import read_bank_excel_files
    p1 = tmp_path / "流水A.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.append(["招商银行流水明细"])  # 第1行标题，表头在第2行
    ws.append(["交易日期", "业务类型", "交易金额", "对手户名"])
    ws.append(["2026-11-01", "汇入汇款", 1200, "甲客户"])
    ws.append(["2026-11-02", "对公转账出", -800, "乙供应商"])
    wb.save(p1)

    p2 = tmp_path / "流水B.xlsx"
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.append(["交易日期", "交易类型", "发生额", "对方名称"])  # 表头直接第1行
    ws2.append(["2026-11-03", "结息", 35.5, ""])
    wb2.save(p2)

    recs, keys, stats, errors, dup = read_bank_excel_files([p1, p2])
    assert len(recs) == 3 and not errors and dup == 0
    assert len(keys) == 2
    assert sum(s[1] for s in stats) == 3
    # 再次导入相同范围时按 already_keys 去重
    recs2, keys2, stats2, errors2, dup2 = read_bank_excel_files([p1, p2], already_keys=keys)
    assert not recs2 and dup2 == 2 and not errors2

    # 坏文件不影响其他文件导入
    bad = tmp_path / "坏文件.xlsx"
    bad.write_bytes(b"not an excel")
    recs3, _k3, _s3, errors3, _d3 = read_bank_excel_files([p1, bad], already_keys=set())
    assert len(recs3) == 2 and len(errors3) == 1 and errors3[0][0] == "坏文件.xlsx"


def test_record_status_output_override_allows_new_pdf_template():
    from excel_entry.app import record_status
    rec = _rec({"交易日期": "2026-11-01"})
    rec.output = r"C:/out/招行-账务明细清单.pdf"
    assert record_status(rec, [], True)[0] == "已导出"
    assert record_status(rec, [], True, output_override="")[0] == "可导出"
