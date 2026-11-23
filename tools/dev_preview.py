"""Design preview: fill the record table with sample rows to review the visual style.

Uses the real refresh path so statuses, counts and the inline detail panel behave
exactly like the shipped program. Business acceptance must go through the normal
import entry in the app.
"""
from __future__ import annotations

import os

from excel_entry.app import App
from excel_entry.domain import Record, Value


SAMPLES = [
    ("2026-07-01", "青禾商贸有限公司", "汇入", "38,560.00", "合同首付款"),
    ("2026-07-01", "临川供应链管理", "汇出", "1,276.80", "运输费"),
    ("2026-07-02", "南桥科技集团", "汇入", "106,240.50", "项目第二期"),
    ("2026-07-03", "嘉和实业股份", "汇出", "945.00", "服务费"),
    ("2026-07-05", "松原贸易（上海）", "汇入", "9,800.00", "预付款"),
    ("2026-07-06", "恒信物流有限公司", "汇出", "3,420.00", "仓储及装卸费"),
    ("2026-07-08", "明远新材料", "汇入", "52,000.00", "货款 · 合同 HT-2026-071"),
    ("2026-07-09", "中泰建设集团", "汇出", "18,600.00", "结算尾款 · 第三期"),
    ("2026-07-10", "瑞丰电子科技", "汇入", "7,200.00", "保证金退回"),
    ("2026-07-12", "东方精密制造", "汇出", "2,150.00", "设备维保费"),
    ("2026-07-15", "凯达运输服务", "汇入", "4,680.00", "往来款结算"),
    ("2026-07-16", "金石机械有限公司", "汇出", "31,900.00", "采购预付款"),
]

SOURCE = r"D:\预览\七月银行流水.xlsx | 流水明细!{}"

# 这些下标补全对方账号与开户行，用来展示「可导出」；其余故意留缺口展示「待核对」
COMPLETE = {0, 2, 5, 8, 11}


def build_records() -> list[Record]:
    records = []
    for offset, (date, party, direction, amount, summary) in enumerate(SAMPLES):
        row = 4 + offset
        fields = {
            "时间戳": Value(text=date, source=SOURCE.format(f"B{row}")),
            "交易日期": Value(text=date, source=SOURCE.format(f"B{row}")),
            "对方户名": Value(text=party, source=SOURCE.format(f"C{row}")),
            "金额": Value(text=amount, source=SOURCE.format(f"D{row}")),
            "摘要": Value(text=summary, source=SOURCE.format(f"E{row}")),
            "回单类型": Value(text=direction, source=SOURCE.format(f"F{row}")),
        }
        side = "转入金额" if direction == "汇入" else "转出金额"
        fields[side] = Value(text=amount, source=SOURCE.format(f"D{row}"))
        if offset in COMPLETE:
            fields["对方账号"] = Value(text="6222 8888 9999 0000", source=SOURCE.format(f"G{row}"))
            fields["对方开户行"] = Value(text="中国银行深圳分行", source=SOURCE.format(f"H{row}"))
        record = Record()
        record.fields = fields
        record.direction = direction
        records.append(record)
    return records


def fill(app: App) -> None:
    app.common = {
        "本方户名": "示例科技有限公司",
        "本方账号": "6222 0000 1111 2222",
        "本方开户行": "工商银行深圳科技园支行",
        "本方开户行号": "1025 8400 1234",
    }
    records = build_records()
    limit = int(os.environ.get("PREVIEW_LIMIT", "0"))
    if limit:
        records = records[:limit]
    app.records = records
    # 造出三种终态，好确认状态色块与计数
    if len(records) > 7:
        records[7].output = r"D:\输出\008_汇出.xlsx"
    if len(records) > 4:
        records[4].skipped = True
    app.refresh_records()
    app.batch_name.set("七月银行流水")
    app.empty_state.place_forget()


def main() -> None:
    app = App()
    fill(app)
    page = os.environ.get("PREVIEW_PAGE")
    if page:
        app.switch_page(page)
    if os.environ.get("PREVIEW_EXPAND"):
        def expand():
            target = app.records[1]
            app.table.select(target.id)
            app.table.toggle_detail(target.id)
        app.after(400, expand)
    if os.environ.get("PREVIEW_CONFIRM"):
        def confirm():
            target = app.records[1]
            app.table.select(target.id)
            app.table.toggle_detail(target.id)
            app.after(700, lambda: app.confirm_inline(target, "汇出"))
        app.after(400, confirm)
    if os.environ.get("PREVIEW_FILTER"):
        app.after(500, app.toggle_pending_filter)
    dialog = os.environ.get("PREVIEW_DIALOG")
    if dialog:
        app.after(600, getattr(app, dialog))
    shot = os.environ.get("PREVIEW_SHOT")
    if shot:
        def grab():
            from PIL import ImageGrab
            from excel_entry.ui_kit import MenuPopup
            # 抓屏前把窗口提到最前，否则截到的是挡在上面的浏览器；
            # 菜单开着时不能 lift，否则菜单失焦会自己关掉
            if MenuPopup._active is None:
                app.lift()
                app.update()
            app.after(250, lambda: ImageGrab.grab().save(shot))
        # 等菜单 / 展开动画落定再抓，避免截到中间态
        app.after(int(os.environ.get("PREVIEW_SHOT_DELAY", "1800")), grab)
    app.mainloop()


if __name__ == "__main__":
    main()
