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
MONEY_FMT = '#,##0.00"  "'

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


def build_data_rows(ws, first_row=6, count=12):
    for r in range(first_row, first_row + count):
        for col in COLS:
            # 按官方原版：「证件号码」「账目年月」两列数据顶端对齐（文字贴单元格
            # 上沿；官方实测距上边 2.2 / 3.0pt，其余列居中留白 7.7pt），
            # 其余列垂直居中；字体统一用 STSong 复现官方的数字宽度。
            vertical = "top" if col in "CG" else "center"
            if col == "A":
                style(ws, f"{col}{r}", None, size=9, align="center",
                      valign=vertical, font_name=FONT_DATA)
            elif col in "BCDE":
                style(ws, f"{col}{r}", None, size=9, align="left",
                      valign=vertical, font_name=FONT_DATA)
            elif col in "FG":
                style(ws, f"{col}{r}", None, size=8, align="left",
                      valign=vertical, font_name=FONT_DATA)
            else:
                style(ws, f"{col}{r}", None, size=8, align="right",
                      valign=vertical, numfmt=MONEY_FMT, font_name=FONT_DATA)


def build_total_row(ws, r=18):
    merged(ws, f"A{r}:C{r}")
    style(ws, f"A{r}", "合计：", size=9, align="center", border=False, font_name=FONT_DATA)
    style(ws, f"D{r}", None, size=9, align="left", font_name=FONT_DATA)
    merged(ws, f"E{r}:H{r}")
    style(ws, f"E{r}", None, size=9, border=False)
    for col in "IJKL":
        style(ws, f"{col}{r}", None, size=8, align="right", numfmt=MONEY_FMT,
              font_name=FONT_DATA)


def build_footer_rows(ws):
    style(ws, "F19", "第1页", size=9, align="center", border=False)
    style(ws, "G19", "共1页", size=9, align="right", border=False)
    style(ws, "B20", "打印人:", size=9, align="left", border=False)
    # 打印日期标签是模板静态文字（I21 超出部分借空的 J21 显示）；
    # 日期值由引擎写进 K21（字段坐标见模板 JSON），避免标签被相邻非空单元格截断。
    style(ws, "I21", "打印日期:", size=9, align="left", border=False, indent=3)
    style(ws, "J21", None, size=9, align="left", border=False)
    style(ws, "K21", None, size=9, align="left", border=False)


def build_sheet(ws, first: bool, params):
    set_columns(ws, params)
    prelude = params["first_heights"] if first else params["next_heights"]
    heights = {int(k): float(v) for k, v in prelude.items()}
    heights.update({4: 20.25, 5: 19.5})
    for r in range(6, 18):
        heights[r] = 21.0
    heights.update({18: 21.0, 19: 37.5, 20: 26.25, 21: 133.5})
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
    build_data_rows(ws, 6, 12)
    build_total_row(ws, 18)
    build_footer_rows(ws)
    setup_page(ws, 21, params)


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
