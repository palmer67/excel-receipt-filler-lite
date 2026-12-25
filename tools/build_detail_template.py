"""生成医保缴费明细 xlsx 版式模板（首页 / 续页 两个工作表）。

版式数值来源：《明细表工具_交接说明.md》第 4 节定版坐标（750x595 页面）。
WPS 打印到 A4 横向（841.85x595.25）时，内容整体水平居中：模板 x = 样张 x + 45.925。
本脚本只负责生成版式 xlsx；字段坐标、列映射与来源规则在 templates/医保缴费明细.json。

用法：python tools/build_detail_template.py [输出路径]
"""
from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.worksheet.page import PageMargins

COLS = "ABCDEFGHIJKL"
THIN = Side(style="thin", color="000000")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
# 官方整表（含表头、页眉页脚）统一用 STSong-Light（Adobe 中文版「Adobe 宋体 Std L」，
# PostScript 名 AdobeSongStd-Light，数字宽 0.462em、行高度量与官方一致）。该字体不随
# Windows 自带，由工具随包内置并在导出前自动注册到用户字体（excel_entry/fonts.py），
# 模板里写中文族名「Adobe 宋体 Std L」，WPS 导出的 PDF 字体会是 AdobeSongStd-Light。
FONT = "Adobe 宋体 Std L"
FONT_DATA = "Adobe 宋体 Std L"
# 金额列右对齐时 WPS 几乎贴住右边框（约 0.8pt），官方原版留白 5pt；自定义数字格式
# 末尾加两个引号空格（每个约 2pt）把数字向左推 4pt，落点约 4.8pt，与官方一致。
# 官方金额一律不带千分位（1500.20 而不是 1,500.20），所以格式用 0.00 而非 #,##0.00。
MONEY_FMT = '0.00"  "'
# 数据区左对齐列的左边距：官方文字离左边框约 5.2~5.9pt，WPS 左对齐默认只留 1.5~2.7pt。
# Excel 的 indent 在 WPS 里 1 级约 13.5pt 太宽，改在数字格式的文本占位 @ 前加引号空格
# （引号里的空格在 WPS 里不进单元格值、只影响显示）：9pt 列 1 个空格约 +2pt（留白 4.5pt），
# 8pt 列 2 个空格约 +3.7pt（留白 5.2pt，官方 5.6pt）。
# 实测 WPS 里 9pt 一个引号空格约 +2.0pt、一个 hair space（U+200A）约 +0.5pt：
# 官方左边距 9pt 列 5.7~5.9pt、8pt 列 5.5pt，故 9pt 列用「1 空格 + 2 hair」≈5.5pt，
# 8pt 列用「2 空格 + 1 hair」≈5.5pt，与官方差 <0.5pt（不占单元格实际值，只影响显示）。
LEFT_PAD_9 = '" \u200a\u200a"@'
LEFT_PAD_8 = '"  \u200a"@'
# 页码单元格（「第N页」「共M页」，左对齐）文本格式前导不可见空格：一个 en space（U+2002，
# 9pt 约 4.5pt）把「第1页」墨迹左缘放到 x≈327.1（官方 327.25）；8 个 en + 1 个 thin
# （U+2009，约 1.8pt）把「共1页」左缘放到 x≈404.75（与官方一致）。
FOOTER_PAGE_FMT = '"\u2002"@'
FOOTER_TOTAL_FMT = '"\u2002\u2002\u2002\u2002\u2002\u2002\u2002\u2002\u2009"@'
# 每页数据行数：首页 12 条、续页 13 条（续页模板在数据区多 1 行，合计行/页码等随之下移）
ROWS_FIRST = 12
ROWS_NEXT = 13

# 校准后的版式参数（由 WPS 打印预览实测对版得出，勿随意改动）
DEFAULTS = {
    "left_margin_pt": 65.93,
    "right_margin_pt": 63.0,
    "footer_margin_in": 0.10,
    # 列宽（字符单位）；WPS 实测 1 字符单位 = 5.52pt
    "widths": [3.9583, 9.442, 16.8496, 9.4728, 14.5381, 7.9873,
               11.9293, 8.8551, 11.7682, 11.7826, 11.1087, 11.1594],
    "first_heights": {"1": 16.4, "2": 16.84, "3": 37.26},
    "next_heights": {"1": 6.75, "2": 8.25, "3": 35.25},
}


def font(size, name=FONT):
    return Font(name=name, size=size)


def style(ws, coord, value=None, *, size=9, align="left", valign="center",
          wrap=False, border=True, numfmt=None, indent=0, font_name=FONT):
    cell = ws[coord]
    if value is not None:
        cell.value = value
    cell.font = font(size, font_name)
    cell.alignment = Alignment(horizontal=align, vertical=valign, wrap_text=wrap,
                               indent=indent)
    if border:
        cell.border = BOX
    if numfmt:
        cell.number_format = numfmt
    return cell


def outline(ws, region):
    """合并区域外框：沿区域边缘逐格给边（WPS 里只给锚点格设边框会缺线）。"""
    from openpyxl.utils import range_boundaries
    c1, r1, c2, r2 = range_boundaries(region)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            cell.border = Border(
                left=THIN if c == c1 else Side(),
                right=THIN if c == c2 else Side(),
                top=THIN if r == r1 else Side(),
                bottom=THIN if r == r2 else Side(),
            )


def merged(ws, region, border=True):
    ws.merge_cells(region)
    if border:
        outline(ws, region)
    return ws[region.split(":")[0]]


def setup_page(ws, rows, params):
    ws.sheet_view.showGridLines = False
    ws.page_setup.paperSize = 9
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = False
    ws.page_setup.scale = 100
    ws.page_margins = PageMargins(
        left=params["left_margin_pt"] / 72.0,
        right=params["right_margin_pt"] / 72.0,
        top=0.0, bottom=0.0, header=0.0, footer=params["footer_margin_in"],
    )
    ws.print_area = f"A1:L{rows}"


def set_columns(ws, params):
    for col, w in zip(COLS, params["widths"]):
        ws.column_dimensions[col].width = round(float(w), 4)


def build_header(ws):
    for col in ("A", "B", "C", "D", "E", "G", "K", "L"):
        merged(ws, f"{col}4:{col}5")
    style(ws, "A4", None, border=False)
    style(ws, "B4", "人员姓名", align="center", border=False)
    style(ws, "C4", "证件号码", align="center", border=False)
    style(ws, "D4", "人员类型", align="center", border=False)
    style(ws, "E4", "险种类型", align="center", border=False)
    style(ws, "G4", "账目年月", align="center", border=False)
    style(ws, "K4", "缴费总金额", align="center", border=False)
    style(ws, "L4", "划拨金额", align="center", border=False)
    merged(ws, "F4:F5")
    # 两行表头（费款所属期 / 单位缴费基数）官方原版在合并格内偏下（墨迹 87.7~106.3pt，
    # 居中时只有 81.2~100.8pt 偏高约 6.5pt）：文本前留一个空行再垂直居中，整体下移半行
    # （约 5.8pt）落到 87.0~106.6pt，与官方差小于 1pt。
    style(ws, "F4", "\n费款所属\n期", align="center", wrap=True, border=False)
    merged(ws, "H4:H5")
    style(ws, "H4", "\n单位缴费基\n数", align="center", wrap=True, border=False)
    merged(ws, "I4:J4")
    style(ws, "I4", "职工基本医疗保险缴费", align="center", border=False)
    style(ws, "I5", "单位实缴金额", align="center")
    style(ws, "J5", "个人实缴金额", align="center")


def build_data_rows(ws, first_row=6, count=ROWS_FIRST):
    for r in range(first_row, first_row + count):
        for col in COLS:
            # 按官方原版：「证件号码」「账目年月」两列数据顶端对齐（文字贴单元格
            # 上沿；官方实测距上边 2.2 / 3.0pt，其余列居中留白 7.7pt），
            # 其余列垂直居中；字体统一用官方原版 Adobe 宋体 Std L。
            # 左对齐列（B–G）用文本格式前导空格补左边距（见 LEFT_PAD_9 / LEFT_PAD_8）。
            vertical = "top" if col in "CG" else "center"
            if col == "A":
                style(ws, f"{col}{r}", None, size=9, align="center",
                      valign=vertical, font_name=FONT_DATA)
            elif col in "BCDE":
                style(ws, f"{col}{r}", None, size=9, align="left",
                      valign=vertical, numfmt=LEFT_PAD_9, font_name=FONT_DATA)
            elif col in "FG":
                style(ws, f"{col}{r}", None, size=8, align="left",
                      valign=vertical, numfmt=LEFT_PAD_8, font_name=FONT_DATA)
            else:
                style(ws, f"{col}{r}", None, size=8, align="right",
                      valign=vertical, numfmt=MONEY_FMT, font_name=FONT_DATA)


def build_total_row(ws, r=18):
    merged(ws, f"A{r}:C{r}")
    style(ws, f"A{r}", "合计：", size=9, align="center", border=False, font_name=FONT_DATA)
    style(ws, f"D{r}", None, size=9, align="left", numfmt=LEFT_PAD_9, font_name=FONT_DATA)
    merged(ws, f"E{r}:H{r}")
    style(ws, f"E{r}", None, size=9, border=False)
    for col in "IJKL":
        style(ws, f"{col}{r}", None, size=8, align="right", numfmt=MONEY_FMT,
              font_name=FONT_DATA)


def build_footer_rows(ws, r=19):
    # 页码行 r、打印人行 r+1、打印日期行 r+2（续页多一行数据，整块下移 1 行）
    # 页码「第N页」「共M页」字体与正文一致（Adobe 宋体 Std L 9pt 常规，无粗体/放大）。
    # 位置按官方 YD PDF 实测：官方左组墨迹 x=327.25pt、右组 x=404.75pt，两组间距 56.42pt。
    # 原来 F 居中（331.9）、G 右对齐（406.8），比官方右偏 4.7/2.1pt、间距窄 2.8pt。
    # 改两格左对齐，用文本格式前导不可见空格定位（9pt 时 en space U+2002≈4.5pt、
    # thin U+2009≈1.8pt）：F 前 1 en → 327.08，G 前 8 en + 1 thin → 404.75（与官方同点），
    # 两组间距 56.25（官方 56.42），实测左右边界与官方差 ≤0.2pt。不要改成实际空格：
    # WPS 导出时会裁掉单元格值末尾/开头的普通空格。
    style(ws, f"F{r}", "第1页", size=9, align="left", numfmt=FOOTER_PAGE_FMT, border=False)
    style(ws, f"G{r}", "共1页", size=9, align="left", numfmt=FOOTER_TOTAL_FMT, border=False)
    style(ws, f"B{r + 1}", "打印人:", size=9, align="left", border=False)
    # 打印日期标签是模板静态文字（超出部分借空的 J 列显示）；
    # 日期值由引擎写进 K{r+2}（字段坐标见模板 JSON），避免标签被相邻非空单元格截断。
    style(ws, f"I{r + 2}", "打印日期:", size=9, align="left", border=False, indent=3)
    style(ws, f"J{r + 2}", None, size=9, align="left", border=False)
    style(ws, f"K{r + 2}", None, size=9, align="left", border=False)


def build_sheet(ws, first: bool, params):
    set_columns(ws, params)
    count = ROWS_FIRST if first else ROWS_NEXT
    total_row = 6 + count
    footer_row = total_row + 1
    last_row = footer_row + 2
    prelude = params["first_heights"] if first else params["next_heights"]
    heights = {int(k): float(v) for k, v in prelude.items()}
    heights.update({4: 20.25, 5: 19.5})
    for r in range(6, total_row + 1):
        heights[r] = 21.0
    heights.update({footer_row: 37.5, footer_row + 1: 26.25, footer_row + 2: 133.5})
    for r, h in heights.items():
        ws.row_dimensions[r].height = h

    if first:
        # 与官方样张页眉一致：行 1 留空作顶部间距，行 2 放小抬头与居中标题且顶端平齐
        # （官方两者文字顶都在 y≈20.5pt）；标题居中于 F:G 两列（中心与官方差约 0.6mm）。
        merged(ws, "A2:C2", border=False)
        style(ws, "A2", "表:医保网上办事大厅", size=9, align="left", valign="top", border=False)
        merged(ws, "F2:G2", border=False)
        style(ws, "F2", "单位缴费明细表", size=14, align="center", valign="top", border=False)
    merged(ws, "A3:C3", border=False)
    style(ws, "A3", "单位编号：", size=9, align="left", border=False)
    merged(ws, "E3:H3", border=False)
    style(ws, "E3", "单位名称：", size=9, align="left", border=False, indent=1)

    build_header(ws)
    build_data_rows(ws, 6, count)
    build_total_row(ws, total_row)
    build_footer_rows(ws, footer_row)
    setup_page(ws, last_row, params)


def build_template(destination: Path, params=None) -> Path:
    params = {**DEFAULTS, **(params or {})}
    wb = Workbook()
    ws = wb.active
    ws.title = "首页"
    build_sheet(ws, True, params)
    ws2 = wb.create_sheet("续页")
    build_sheet(ws2, False, params)
    wb.save(destination)
    wb.close()
    return destination


if __name__ == "__main__":
    target = (Path(sys.argv[1]) if len(sys.argv) > 1
              else Path(__file__).resolve().parents[1] / "templates" / "医保缴费明细.xlsx")
    build_template(target)
    print("saved", target)
