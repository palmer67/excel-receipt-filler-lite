from __future__ import annotations

import json
import os
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from excel_entry.detail_export import export_detail, render_detail_pdf
from excel_entry.domain import Record, Value
from excel_entry.workbooks import load_template

ROOT = Path(__file__).resolve().parents[1]


def detail_config():
    config, _ = load_template(ROOT / "templates" / "医保缴费明细.json")
    return config


def sample_records(count=29):
    records = []
    for i in range(1, count + 1):
        values = {"列1": str(i), "人员姓名": f"测试{i}", "证件号码": "35050019900101001X",
                  "人员类型": "职工在职", "险种类型": "生育保险", "费款所属\n期": "202605",
                  "账目年月": "202605-202605", "单位缴费基数": "4433",
                  "职工基本医疗保险缴费": "22.17", "列13": "0",
                  "缴费总金额": "22.17", "划拨金额": "0"}
        records.append(Record({k: Value(v, "合成资料") for k, v in values.items()}))
    # 源表自带合计行应被剔除，合计按明细重算。
    records.append(Record({"列1": Value("合计：", "合成资料"),
                           "缴费总金额": Value("99999", "合成资料")}))
    return records


def test_detail_template_loads_without_workbook():
    config = detail_config()
    assert config["kind"] == "detail"
    assert len(config["layout"]["column_bounds"]) == len(config["layout"]["columns"]) + 1


@pytest.mark.skipif(not os.environ.get("DETAIL_TEMPLATE_FONT"),
                    reason="需要 DETAIL_TEMPLATE_FONT 指向宋体文件")
def test_export_detail_paginates_and_totals(tmp_path):
    import pymupdf

    xlsx, pdf = export_detail(sample_records(), detail_config(), tmp_path,
                              {"单位编号": "123", "单位名称": "合成单位",
                               "打印日期": "2026年05月05日"})
    assert xlsx.is_file() and pdf.is_file()
    doc = pymupdf.open(pdf)
    assert len(doc) == 3  # 29 人，每页 12 行
    text = "".join(page.get_text() for page in doc)
    assert "单位缴费明细表" in text
    assert "643. -" not in text
    assert "642.93" in text  # 22.17 * 29，源表合计行 99999 未计入
    assert "99999" not in text
    for page in doc:
        assert page.get_images() == []  # 无印章/二维码图片


@pytest.mark.skipif(not os.environ.get("DETAIL_TEMPLATE_FONT"),
                    reason="需要 DETAIL_TEMPLATE_FONT 指向宋体文件")
def test_render_detail_empty_rows(tmp_path):
    import pymupdf

    destination = render_detail_pdf([], detail_config(), tmp_path / "empty.pdf", {})
    doc = pymupdf.open(destination)
    assert len(doc) == 1
