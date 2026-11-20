"""Run a local, synthetic-public-info integration check against an input workbook."""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from excel_entry.domain import direction_and_issues
from excel_entry.excel_input import read_excel
from excel_entry.workbooks import create_receipt_template, export_record, load_template, validate_record


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("workbook", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--sheet", default="Sheet1")
    parser.add_argument("--header", type=int, default=4)
    parser.add_argument("--first-row", type=int, default=5)
    parser.add_argument("--last-row", type=int, default=44)
    args = parser.parse_args()

    records = read_excel(args.workbook, args.sheet, args.header, args.first_row, args.last_row)
    output = args.output.resolve()
    common = {"本方户名": "合成测试名称", "本方账号": "000000000000000001", "本方开户行": "合成测试银行"}
    mappings = {
        "对方户名": "对方单位", "对方账号": "对方账号", "对方开户行": "对方行名",
        "本方户名": "公共:本方户名", "本方账号": "公共:本方账号", "本方开户行": "公共:本方开户行",
        "转入金额": "转入金额", "转出金额": "转出金额", "回单类型": "回单类型",
        "时间戳": "交易时间", "摘要": "摘要", "用途": "用途", "交易流水号": "回单号",
    }
    templates = {}
    for direction in ("汇入", "汇出"):
        config_path = create_receipt_template(output / "templates", direction)
        config, workbook = load_template(config_path)
        config["mappings"] = mappings
        config["mappings_confirmed"] = True
        templates[direction] = config, workbook
    results = []
    for index, record in enumerate(records, 1):
        direction, _, issues = direction_and_issues(record, mappings, common)
        template = templates.get(direction)
        if template:
            issues = validate_record(record, template[0], common)[2]
        if issues or not template:
            results.append((index + args.first_row - 1, "needs review", issues))
            continue
        export_record(record, template[0], template[1], output, common, index)
        results.append((index + args.first_row - 1, "exported", []))
    print({"records": len(records), "exported": sum(status == "exported" for _, status, _ in results),
           "needs_review_rows": [row for row, status, _ in results if status != "exported"],
           "review_reasons": [(row, reasons) for row, status, reasons in results if status != "exported"],
           "synthetic_public_values_used": True, "output_count": len(list(output.glob("*.xlsx")))})


if __name__ == "__main__":
    main()
