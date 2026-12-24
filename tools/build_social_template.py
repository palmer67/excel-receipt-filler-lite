"""生成养老 / 工伤「社会保险缴费明细表」xlsx 版式模板（首页 / 续页 两个工作表）。

版式数值来自官方 YD PDF（焦点202605养老保险YD.pdf / 焦点202605工伤保险-YD.pdf）
逐项测量：页面 A4 横向，表格 x 20–800pt（14 列），首页表格顶 164.5pt、
续页表格顶 106.5pt，两行表头 20/17pt，明细 14 行 × 24pt，尾页合计行 16pt，
合计行下两行签名（负责人 / 缴费单位），页码用工作表页脚「第 &P 页 共 &N 页」。

用法：python tools/build_social_template.py [输出路径]
"""
from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import range_boundaries
from openpyxl.worksheet.page import PageMargins

COLS = "ABCDEFGHIJKLMN"
# 官方 YD PDF 的表格线是 0.5pt 细线；WPS 把 openpyxl 的 thin 导出成约 0.96pt 的实心线，
# 看上去比原表粗一倍，改用 hair（导出为发丝线，视觉粗细最接近原表）。
THIN = Side(style="hair", color="000000")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FONT = "宋体"
# 左上三行按官方 STSong-Light 的比例宽度排版：宋体在 WPS 里把 ASCII 一律按半个汉字宽导出，
# 网址行会比官方宽 50pt 伸到标题下方、校验码行也会越过标题起点；改用与官方字形最接近的字体：
# 第 1 行 STSong（华文宋体，同官方 STSong-Light），第 3 行 Times New Roman（中文回退宋体），
# 第 2 行纯中文保持宋体。
FONT_SONG = "STSong"
FONT_LATIN = "Times New Roman"
# 字号微调（官方三行都是 10pt，但 WPS 里 STSong 的 ASCII 比官方 STSong-Light 略宽：
# 32 位检验码行 10pt 宽 217.6 vs 官方 214.4，右端 253.0 越过 16pt 标题左端 250.4 约 2.6pt，
# 放大看“尾号 607”会顶到标题“2026”下方。缩到 9.8 后行宽≈213.3、右端≈248.7，
# 落在标题左端之前约 1.7pt，与官方“刚好相接不重叠”（249.4 vs 249.0）接近；
# URL 行 10pt 宽 193.8 vs 官方 190.7，缩到 9.8 后右端≈227，贴近官方 225.7。
CODE_FONT_SIZE = 9.8
URL_FONT_SIZE = 9.8
# 官方原 PDF 右侧标签（经办机构/经办日期/险种类型）起点 x=609，K 列从 600 开始；
# WPS 会裁掉单元格文本开头的普通空格/全角空格，用 en space + thin space 微移 +7.7pt 对齐到 609.25。
RIGHT_LABEL_SHIFT = "\u2002\u2009"

DETAIL_START = 11
ROWS_PER_PAGE = 14
TOTAL_ROW = DETAIL_START + ROWS_PER_PAGE          # 25 合计行
SIGN_ROWS = (TOTAL_ROW + 1, TOTAL_ROW + 2)        # 26 负责人 / 27 缴费单位
LAST_ROW = SIGN_ROWS[1]

# 与 WPS 实测一致：1 列宽单位 ≈ 5.52pt
DEFAULTS = {
    "left_margin_pt": 20.0,
    "right_margin_pt": 30.0,
    "footer_margin_in": 0.2875,
    # 官方表格列宽（pt）：A..N
    "col_widths_pt": [26, 104, 50, 40, 60, 100, 50, 50, 40, 60, 40, 60, 40, 60],
    # 首页（见官方 pdf 实测，行 1–8 合计 162.75pt 不变，表格顶线位置不动）：
    # - 行 1 + 行 2 = 67.5（标题底对齐到行 2 底部，位置不变；行 2 留 17.25 让 16pt 标题
    #   的上沿完整落在单元格裁剪区内，不被 WPS 裁掉）；
    # - 行 3 = 13.0：STSong 10pt 墨迹高 9.25、距行顶 3.4，行裁剪区需 ≥12.65；
    # - 行 4 = 12.2：宋体 10pt 纯中文行，需 ≥12.05；
    # - 行 5 = 13.0：Times New Roman 9.8pt 含 URL 下伸部，需 ≥12.7；
    # - 行 6 = 8.4：K5:N6 底部对齐的“经办机构(签章)”底边落在 115.5（官方 y≈103 起），
    #   同时行 7 起点上提到 115.5（原 120.75）；
    # - 行 7 = 20.0：社保编码 / 经办日期由 top 改垂直居中，落在 y≈120（官方 120）；
    # - 行 8 = 28.65：单位名称 / 险种类型 top 对齐落在 y≈138（官方 138），
    #   行 1–8 合计仍为 162.75，表格顶线位置不动。
    "first_heights": {
        1: 50.25, 2: 17.25, 3: 13.0, 4: 12.2, 5: 13.0, 6: 8.4, 7: 20.0, 8: 28.65,
        9: 20.25, 10: 17.25, 25: 16.5, 26: 36.75, 27: 29.25,
    },
    # 续页：没有标题 / 检验码，经办机构等三行上移（行号与首页相同，行 1 高 37.5 + 4 行 0.75）
    "next_heights": {
        1: 37.5, 2: 0.75, 3: 0.75, 4: 0.75, 5: 0.75, 6: 17.25, 7: 18.0, 8: 29.25,
        9: 20.25, 10: 17.25, 25: 16.5, 26: 36.75, 27: 29.25,
    },
}

# 表头（两行）：(region, 文字, 是否有边框) —— 8pt 居中
HEADER_CELLS = (
    ("A9:A10", "序号"), ("B9:B10", "居民身份证号码"), ("C9:C10", "姓名"),
    ("D9:D10", "本期正常\n实缴月数"), ("E9:E10", "本期正常缴费基\n数"), ("F9:F10", "险种类型"),
    ("G9:H9", "缴费金额"),
    ("I9:I10", "本期补缴\n月数"), ("J9:J10", "本期补缴基数"),
    ("K9:K10", "本期政策\n性月数"), ("L9:L10", "本期政策性基数"),
    ("M9:M10", "本期缴费\n月数合计"), ("N9:N10", "本期缴费基数合\n计"),
)
SUB_HEADER = (("G10", "单位"), ("H10", "个人"))

# 明细 / 合计行数字格式：列 → number_format（None 表示文本居中）
COLUMN_FORMATS = {
    "A": None, "B": None, "C": None, "D": "0", "E": "0.00", "F": None,
    "G": "#,##0.00", "H": "#,##0.00", "I": "0", "J": "#,##0.00",
    "K": "0", "L": "#,##0.00", "M": "0", "N": "#,##0.00",
}


def font(size, name=FONT):
    return Font(name=name, size=size)


def style(ws, coord, value=None, *, size=10, align="center", valign="center",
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
    """合并区域外框：沿边缘逐格给边（WPS 里只给锚点格设边框会缺线）。"""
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


def setup_page(ws, params):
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
    ws.print_area = f"A1:N{LAST_ROW}"
    # 页码放工作表页脚：删行/分页不影响，WPS/Excel 自动按实际页数输出
    ws.oddFooter.center.text = "第  &P  页  共  &N  页"
    ws.oddFooter.center.size = 11
    ws.oddFooter.center.font = FONT


def set_columns(ws, params):
    for col, pt in zip(COLS, params["col_widths_pt"]):
        ws.column_dimensions[col].width = round(float(pt) / 5.52, 4)


def build_header_row(ws):
    for region, text in HEADER_CELLS:
        merged(ws, region)
        size = 7.5 if region == "L9:L10" else 8
        style(ws, region.split(":")[0], text, size=size, align="center", wrap=True,
              border=False)
    for coord, text in SUB_HEADER:
        style(ws, coord, text, size=8)


def build_rows(ws):
    for r in range(DETAIL_START, DETAIL_START + ROWS_PER_PAGE):
        for col in COLS:
            style(ws, f"{col}{r}", None, size=10, numfmt=COLUMN_FORMATS[col])
    # 合计行：B 列静态「合计」，其余数值列由引擎在尾页写入
    for col in COLS:
        if col == "B":
            style(ws, f"B{TOTAL_ROW}", "合计", size=10, align="left", indent=4)
        else:
            style(ws, f"{col}{TOTAL_ROW}", None, size=10, numfmt=COLUMN_FORMATS[col])


def build_sheet(ws, first: bool, params):
    set_columns(ws, params)
    heights = params["first_heights"] if first else params["next_heights"]
    for r in range(DETAIL_START, DETAIL_START + ROWS_PER_PAGE):
        ws.row_dimensions[r].height = 24.0
    for r, h in heights.items():
        ws.row_dimensions[int(r)].height = float(h)

    if first:
        # 标题：16pt 居中于表格宽（A:N = 20..800pt，中心 410 与官方 409 一致）
        merged(ws, "A2:N2", border=False)
        style(ws, "A2", None, size=16, align="center", valign="bottom", border=False)
        # 左上小字三行：缩进 1 级（官方 x≈35）；字体见 FONT_SONG / FONT_LATIN 注释，
        # 校验码行 / URL 行的字号见 CODE_FONT_SIZE / URL_FONT_SIZE（避免右端顶到标题左端）
        merged(ws, "A3:E3", border=False)
        style(ws, "A3", None, size=CODE_FONT_SIZE, align="left", valign="top", border=False,
              indent=1, font_name=FONT_SONG)
        merged(ws, "A4:E4", border=False)
        style(ws, "A4", "此件真伪，可通扫描上方二维码进行校验", size=10, align="left",
              valign="top", border=False, indent=1)
        merged(ws, "A5:E5", border=False)
        style(ws, "A5", "或访问https://zwfw.rst.fujian.gov.cn/#/authorize", size=URL_FONT_SIZE,
              align="left", valign="top", border=False, indent=1, font_name=FONT_LATIN)

    # 经办机构(签章)：静态标签（不画章），跨行 5–6 合并。
    # 首页行 6 压到 8.4 后若仍垂直居中，标签会被拉到 y≈100（官方 103），改底部对齐落到 y≈103；
    # 续页行 5 极矮（0.75pt），保持垂直居中（与官方续页 y≈45 一致）。
    # 社保编码 / 经办日期：首页行 7 高 20 且垂直居中，落到官方 y≈120；续页仍 top 对齐（y≈62）。
    # 单位名称 / 险种类型由引擎按 fields 写入（首页与续页同一行号，均 top 对齐到 y≈138 / 80）。
    merged(ws, "K5:N6", border=False)
    style(ws, "K5", RIGHT_LABEL_SHIFT + "经办机构(签章)：", size=11, align="left",
          valign="bottom" if first else "center", border=False)
    row7_align = "center" if first else "top"
    merged(ws, "A7:E7", border=False)
    style(ws, "A7", None, size=11, align="left", valign=row7_align, border=False)
    merged(ws, "K7:N7", border=False)
    style(ws, "K7", None, size=11, align="left", valign=row7_align, border=False)
    merged(ws, "A8:E8", border=False)
    style(ws, "A8", None, size=11, align="left", valign="top", border=False)
    merged(ws, "K8:N8", border=False)
    style(ws, "K8", None, size=11, align="left", valign="top", border=False)

    build_header_row(ws)
    build_rows(ws)

    # 尾页签名行：底部对齐到官方 y（负责人 426–437，缴费单位 455–466）
    merged(ws, f"A{SIGN_ROWS[0]}:E{SIGN_ROWS[0]}", border=False)
    style(ws, f"A{SIGN_ROWS[0]}", None, size=11, align="left", valign="bottom", border=False)
    merged(ws, f"J{SIGN_ROWS[0]}:N{SIGN_ROWS[0]}", border=False)
    style(ws, f"J{SIGN_ROWS[0]}", None, size=11, align="left", valign="bottom", border=False)
    merged(ws, f"A{SIGN_ROWS[1]}:D{SIGN_ROWS[1]}", border=False)
    style(ws, f"A{SIGN_ROWS[1]}", None, size=11, align="left", valign="bottom", border=False)

    setup_page(ws, params)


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
              else Path(__file__).resolve().parents[1] / "templates" / "养老缴费明细.xlsx")
    build_template(target)
    print("saved", target)
