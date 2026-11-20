"""Design preview: fill the record table with sample rows to review the visual style.

This never touches business logic — it only inserts display rows whose iid is the
record id, exactly like refresh_records does.
"""
from __future__ import annotations

import os

from excel_entry.app import App
from excel_entry.domain import Record


SAMPLES = [
    ("2026-07-01 10:22:31", "合成测试公司 01", "汇入", "1,037.01", "货款 · 合同 HT-2026-071"),
    ("2026-07-02 10:22:31", "合成测试公司 02", "汇出", "1,074.02", "服务费"),
    ("2026-07-03 10:22:31", "合成测试公司 03", "汇入", "1,111.03", "预付款"),
    ("2026-07-04 10:22:31", "合成测试公司 04", "汇出", "1,148.04", "结算尾款 · 第三期"),
    ("2026-07-05 10:22:31", "合成测试公司 05", "汇入", "1,185.05", "往来款"),
    ("2026-07-06 10:22:31", "合成测试公司 06", "汇出", "1,222.06", "采购款"),
    ("2026-07-07 10:22:31", "合成测试公司 07", "汇入", "1,259.07", "退款"),
    ("2026-07-08 10:22:31", "合成测试公司 08", "汇出", "1,296.08", "运费及保险"),
    ("2026-07-09 10:22:31", "合成测试公司 09", "汇入", "1,333.09", "货款 · 合同 HT-2026-073"),
    ("2026-07-10 10:22:31", "合成测试公司 10", "汇出", "1,370.10", "仓储费"),
    ("2026-07-11 10:22:31", "合成测试公司 11", "汇入", "1,407.11", "保证金退回"),
    ("2026-07-12 10:22:31", "合成测试公司 12", "汇出", "1,444.12", "设备款"),
]


def build_records() -> list[Record]:
    records = []
    for date, party, direction, amount, summary in SAMPLES:
        record = Record()
        record.fields = {"交易日期": date, "对方户名": party, "金额": amount, "摘要": summary}
        record.direction = direction
        records.append(record)
    return records


def fill(app: App) -> None:
    records = build_records()
    app.records = records
    tree = app.record_tree
    tree.delete(*tree.get_children())
    for index, record in enumerate(records, 1):
        date, party, direction, amount, summary = SAMPLES[index - 1]
        if index in (3, 6, 9, 12):
            status, tag = "可导出", "success"
        elif index == 5:
            status, tag = "已跳过", ""
        else:
            status = "待核对 · 3 项"
            tag = "problem"
        tags = (tag, "band") if index % 2 == 0 else (tag,)
        tree.insert("", "end", iid=record.id, text=f"{index:02d}",
                    image=app.dot_images.get(direction, app.dot_images[""]),
                    values=(date, party, direction, amount, summary, status), tags=tags)
    app.count_vars["total"].set("总 12")
    app.count_vars["ready"].set("可导出 4")
    app.count_vars["review"].set("待核对 7")
    app.count_vars["exported"].set("已导出 1")
    app.empty_state.place_forget()
    app.records_summary.set("双击记录查看来源单元格与核对提示。")
    app.draw_flow()


def main() -> None:
    app = App()
    fill(app)
    dialog = os.environ.get("PREVIEW_DIALOG")
    if dialog:
        app.after(500, getattr(app, dialog))
    app.mainloop()


if __name__ == "__main__":
    main()
