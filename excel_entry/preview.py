from __future__ import annotations

from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
from openpyxl.utils import get_column_letter


def font(size):
    for path in (Path("C:/Windows/Fonts/simsun.ttc"), Path("C:/Windows/Fonts/msyh.ttc")):
        if path.is_file():
            return ImageFont.truetype(str(path), max(8, round(size)))
    return ImageFont.load_default()


def render_sheet(sheet, max_width=1200, with_layout=False):
    # Local screen preview, not an Excel/WPS print renderer.
    max_col, max_row = min(sheet.max_column, 450), min(sheet.max_row, 800)
    widths = [max(1, sheet.column_dimensions[get_column_letter(c)].width * 7) for c in range(1, max_col + 1)]
    heights = [max(1, (sheet.row_dimensions[r].height or 15) / .75) for r in range(1, max_row + 1)]
    scale = min(1.5, max_width / max(1, sum(widths)))
    xs, ys = [10], [10]
    for width in widths:
        xs.append(xs[-1] + width * scale)
    for height in heights:
        ys.append(ys[-1] + height * scale)
    image = Image.new("RGB", (round(xs[-1] + 10), min(12000, round(ys[-1] + 10))), "white")
    draw = ImageDraw.Draw(image)
    merged = {(area.min_row, area.min_col): area for area in sheet.merged_cells.ranges}
    for row in sheet:
        for cell in row:
            r, c = cell.row, cell.column
            if r > max_row or c > max_col:
                continue
            area = merged.get((r, c))
            right = area.max_col if area else c
            bottom = area.max_row if area else r
            x1, y1, x2, y2 = xs[c - 1], ys[r - 1], xs[min(right, max_col)], ys[min(bottom, max_row)]
            if y1 >= image.height:
                continue
            for edge, coords in (("left", (x1, y1, x1, y2)), ("right", (x2, y1, x2, y2)),
                                 ("top", (x1, y1, x2, y1)), ("bottom", (x1, y2, x2, y2))):
                side = getattr(cell.border, edge, None)
                if side is not None and side.style:
                    draw.line(coords, fill="#333333", width=1)
            if cell.value is None:
                continue
            text = str(cell.value)
            face = font((cell.font.sz or 11) / .75 * scale)
            lines, current = [], ""
            for char in text:
                if char == "\n" or (current and draw.textlength(current + char, font=face) > x2 - x1 - 6):
                    lines.append(current)
                    current = "" if char == "\n" else char
                else:
                    current += char
            lines.append(current)
            line_height = face.size + 2
            yy = y1 + max(2, (y2 - y1 - len(lines) * line_height) / 2)
            for line in lines:
                xx = x1 + 3
                if cell.alignment.horizontal == "center":
                    xx = x1 + (x2 - x1 - draw.textlength(line, font=face)) / 2
                draw.text((xx, yy), line, font=face, fill="#111111")
                yy += line_height
    if with_layout:
        # 供界面做点击命中：xs/ys 是每行每列在图片中的像素边界
        return image, {"xs": xs, "ys": ys, "max_col": max_col, "max_row": max_row}
    return image
