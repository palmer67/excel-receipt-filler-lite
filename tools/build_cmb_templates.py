"""从招商银行回单/对账单样本 PDF 提取模板（去除红章与样本值，保留原稿底图与精确坐标）。

用法：
    python tools/build_cmb_templates.py [--src "C:\\Users\\111\\Desktop\\单据"]

产出（均在 templates/ 下，随软件打包分发）：
- pdf_bg/<底版>.pdf：去掉红色电子章、去掉样本业务值后的矢量底版（保留招行 Logo、粉色横线、外框与静态标签）
- 招行-*.json：坐标模板配置（engine="pdf"，company="招商银行"）
"""
from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
import sys

import pymupdf as fitz

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from excel_entry.pdf_template import font_file_path, text_width  # noqa: E402

SONG_FILE = str(font_file_path("song"))
TIMES_FILE = str(font_file_path("times"))

RECEIPT_FILES = [
    ("回单-汇入汇款（模版）.pdf", "招行-汇入汇款.json", "招行-汇入汇款", "汇入", "招行-汇入汇款.pdf"),
    ("回单-汇入汇款（网银互联）（模版）.pdf", "招行-网银互联汇入.json", "招行-网银互联汇入", "汇入", "招行-网银互联汇入.pdf"),
    ("回单-支付（模版）.pdf", "招行-支付出账.json", "招行-支付出账", "汇出", "招行-支付出账.pdf"),
    ("回单-结息（模版）.pdf", "招行-活期结息.json", "招行-活期结息", "汇入", "招行-活期结息.pdf"),
    ("回单-实时代付业务—收款（模版）.pdf", "招行-实时代付收款.json", "招行-实时代付收款", "汇入", "招行-实时代付收款.pdf"),
]

LABEL_TO_FIELD = {
    "交易日期：": ("交易日期", {}),
    "业务类型：": ("业务类型", {"use_sample_as_default": True}),
    "业务编号：": ("业务编号", {}),
    "交易流水：": ("交易流水", {}),
    "相关编号：": ("相关编号", {}),
    "客户编号：": ("客户编号", {}),
    "收款账号：": ("收款账号", {"source": "收款人账号"}),
    "收款人：": ("收款人", {"source": "收款人户名"}),
    "收款开户行：": ("收款开户行", {"source": "收款人开户行"}),
    "付款账号：": ("付款账号", {"source": "付款人账号"}),
    "付款人：": ("付款人", {"source": "付款人户名"}),
    "付款开户行：": ("付款开户行", {"source": "付款人开户行"}),
    "交易金额(小写)：": ("交易金额小写", {"source": "金额", "transform": "cny_lower"}),
    "交易金额(大写)：": ("交易金额大写", {"source": "金额", "transform": "cny_upper"}),
    "交易摘要：": ("交易摘要", {}),
    "业务种类：": ("业务种类", {}),
    "备注：": ("备注", {}),
    "附言：": ("附言", {}),
    "业务参考号：": ("业务参考号", {}),
    "经办：": ("经办", {"size": 7.62}),
    "复核：": ("复核", {"size": 7.62}),
    "授权：": ("授权", {"size": 7.62}),
    "回单编号：": ("回单编号", {}),
}

INTEREST_LABELS = ("计息期间", "计息积数", "利率", "利息", "税率", "利息税")
INTEREST_VALUE_SPEC = {
    "计息期间": {"transform": "date_range_compact"},
    "计息积数": {"transform": "cny_lower"},
    "利率": {"transform": "rate_percent"},
    "利息": {"source": "利息", "transform": "cny_lower"},
    "税率": {"transform": "rate_percent"},
    "利息税": {"transform": "cny_lower"},
}


def _split_segments(chars: list[dict]) -> list[tuple[int, int, list[dict]]]:
    """把一行 span 的字符按 >=2 个连续空格切为若干段，返回 (起始下标, 结束下标, 去首尾空白的字符列表)。"""
    segments = []
    n = len(chars)
    i = 0
    while i < n:
        while i < n and chars[i]["c"].isspace():
            i += 1
        if i >= n:
            break
        start = i
        last_non_space = i
        j = i
        while j < n:
            if chars[j]["c"].isspace():
                k = j
                while k < n and chars[k]["c"].isspace():
                    k += 1
                if k - j >= 2 or k >= n:
                    break
                j = k
            else:
                last_non_space = j
                j += 1
        end = last_non_space + 1
        if end > start:
            segments.append((start, end, chars[start:end]))
        i = j if j > i else i + 1
        while i < n and chars[i]["c"].isspace():
            i += 1
    return segments


def _insert_song(page, x, y, text, size, color=(0, 0, 0)):
    page.insert_font(fontname="F_Song", fontfile=SONG_FILE)
    page.insert_text((round(x, 3), round(y, 3)), text, fontname="F_Song",
                     fontsize=round(size, 3), color=color)


def _insert_times(page, x, y, text, size, color=(0, 0, 0)):
    page.insert_font(fontname="F_Times", fontfile=TIMES_FILE)
    page.insert_text((round(x, 3), round(y, 3)), text, fontname="F_Times",
                     fontsize=round(size, 3), color=color)


ROUTING_BY_NAME = {
    "招行-活期结息": ([{"priority": 90, "any": ["结息", "利息"]}], False),
    "招行-实时代付收款": ([{"priority": 80, "any": ["实时代付", "代付"]}], False),
    "招行-网银互联汇入": ([{"priority": 70, "any": ["网银互联"]},
                          {"priority": 65, "any": ["互联"], "direction": "汇入"}], False),
    "招行-汇入汇款": ([{"priority": 50, "any": ["汇入", "来账"], "direction_not": "汇出"},
                       {"priority": 45, "any": ["收款"], "field": "btype", "direction_not": "汇出"}], True),
    "招行-支付出账": ([{"priority": 40, "any": ["支付", "转账出", "汇出", "付款", "手续费", "扣款"],
                        "direction_not": "汇入"}], True),
}


def _routing_for_name(name):
    return ROUTING_BY_NAME.get(name, ([], False))


def build_receipt(src_pdf: Path, out_bg: Path, name: str, default_direction: str):
    src = fitz.open(src_pdf)
    page = src[0]
    out = fitz.open()
    opage = out.new_page(width=page.rect.width, height=page.rect.height)

    # 1. 原底图（>1000px 宽的背景 JPEG：白底+招行 Logo+粉色横线）放到原 rect
    bg_images = [im for im in page.get_images(full=True) if im[2] > 1000]
    for im in bg_images:
        xref = im[0]
        rects = page.get_image_rects(xref)
        img_bytes = src.extract_image(xref)["image"]
        for r in rects:
            opage.insert_image(r, stream=img_bytes)

    # 2. 黑色外框线
    border_rect = None
    for d in page.get_drawings():
        r = d["rect"]
        if r.width > 500 and r.height > 200:
            border_rect = r
            for item in d.get("items", []):
                if item[0] == "l":
                    opage.draw_line(item[1], item[2], color=d.get("color") or (0, 0, 0),
                                    width=d.get("width") or 0.6)
            if not d.get("items"):
                opage.draw_rect(r, color=d.get("color") or (0, 0, 0), width=d.get("width") or 0.6)
    if border_rect is None:
        opage.draw_rect(fitz.Rect(23.75, 18.31, 571.25, 262.16), color=(0, 0, 0), width=0.6)
    else:
        opage.draw_rect(border_rect, color=(0, 0, 0), width=0.6)

    # 收集所有 span 分段
    spans = []
    for b in page.get_text("rawdict")["blocks"]:
        for line in b.get("lines", []):
            for s in line["spans"]:
                if not s.get("chars"):
                    continue
                full_text = "".join(c["c"] for c in s["chars"]).strip()
                if not full_text:
                    continue
                spans.append(s)

    # 固定底版图层文字先画，记录位置候选
    positions_items = []   # dicts: {key, vx, vy, label_x, size, font, ...spec extras}
    row_anchors = []       # (y, x) 用于计算 max_width 的左侧/右侧占位
    interest_header_labels = []
    interest_value_segments = []

    # 印章验证码位置（Times 小字，位于章中心，默认不填）
    seal_code_pos = None

    for s in spans:
        size = float(s["size"])
        font_name = s["font"]
        if "Times" in font_name and "：" not in full_span_text(s):
            # 章内验证码（如 HPRC337T）
            txt = "".join(c["c"] for c in s["chars"]).strip()
            if 200 < s["origin"][1] < 250 and len(txt) <= 12:
                seal_code_pos = (s["origin"][0], s["origin"][1], size)
            continue

        segs = _split_segments(s["chars"])
        for _a, _b, seg_chars in segs:
            text = "".join(c["c"] for c in seg_chars)
            x0, y0 = seg_chars[0]["origin"]
            if size > 12:
                # 标题（如 入 账 回 单）：整段画在底版
                _insert_song(opage, x0, y0, text, size)
                row_anchors.append((round(y0, 1), x0))
                continue
            if "：" in text:
                idx = text.index("：")
                label = text[:idx + 1]
                val_part = text[idx + 1:]
                L = len(label)
                _insert_song(opage, x0, y0, label, size)
                row_anchors.append((round(y0, 1), x0))
                if label in ("经办：", "复核：", "授权："):
                    # 这三个标签纯静态画在底版，其右侧留可选手填字段位置
                    pass
                # 值起点：有样本值则取第一个非空值字符的真实 origin；无值则按宋体字宽+原稿间距推算
                local_pos = 0
                k = L
                while k < len(seg_chars) and seg_chars[k]["c"].isspace():
                    k += 1
                    local_pos += 1
                if k < len(seg_chars):
                    vx = seg_chars[k]["origin"][0]
                else:
                    vx = x0 + text_width(label, "song", size) + 0.87
                row_anchors.append((round(y0, 1), vx))
                if label in LABEL_TO_FIELD:
                    field, extra = LABEL_TO_FIELD[label]
                    spec = {
                        "x": round(vx, 2), "y": round(y0, 2),
                        "size": round(size, 2), "font": "song",
                    }
                    defaults = {}
                    extra = dict(extra)
                    if extra.pop("use_sample_as_default", False):
                        defaults[field] = val_part.strip()
                    if "size" in extra:
                        spec["size"] = extra.pop("size")
                    spec.update(extra)
                    if field == "交易日期":
                        spec["transform"] = "date_cn"
                    positions_items.append((field, spec, defaults, y0, vx, x0))
                else:
                    raise ValueError(f"{src_pdf.name} 未识别的标签：{label}")
            else:
                # 无冒号段：页脚时间戳、网点代码或结息表格行
                if re.match(r"^\d{4}/\d{2}/\d{2}\s+\d{2}:\d{2}", text):
                    spec = {"x": round(x0, 2), "y": round(y0, 2), "size": round(size, 2),
                            "font": "song", "auto_now": True}
                    positions_items.append(("打印时间", spec, {}, y0, x0, x0))
                elif re.match(r"^[A-Z]{2}\d{6}$", text):
                    spec = {"x": round(x0, 2), "y": round(y0, 2), "size": round(size, 2), "font": "song"}
                    positions_items.append(("银行代码", spec, {}, y0, x0, x0))
                elif text in INTEREST_LABELS:
                    _insert_song(opage, x0, y0, text, size)
                    interest_header_labels.append((text, x0, y0, size))
                else:
                    interest_value_segments.append((text, x0, y0, size))

    # 结息小表值位置：按 x 排序与表头标签一一配对
    if interest_value_segments:
        header_by_y = sorted(interest_header_labels, key=lambda t: t[1])
        vals_sorted = sorted(interest_value_segments, key=lambda t: t[1])
        label_names = [item[0] for item in sorted(interest_header_labels, key=lambda t: t[1])]
        # 若利率/利息/税率/利息税顺序严格与 INTEREST_LABELS 匹配则用之
        if len(vals_sorted) == len(label_names):
            for (val_text, x0, y0, size), (field_name, _hx, _hy, _hs) in zip(vals_sorted, header_by_y):
                extra = dict(INTEREST_VALUE_SPEC.get(field_name, {}))
                spec = {"x": round(x0, 2), "y": round(y0, 2), "size": round(size, 2), "font": "song"}
                spec.update(extra)
                positions_items.append((field_name, spec, {}, y0, x0, x0))

    # 组装 positions（按键排序、计算 max_width）
    positions = {}
    defaults_all = {}
    for field, spec, dflt, y0, vx, label_x in sorted(positions_items, key=lambda t: (round(t[3], 1), t[4])):
        # 找同一基线行上右侧最近的参照物 x（label_x 或 vx）
        right_refs = [ax for (ay, ax) in row_anchors if abs(ay - round(y0, 1)) < 1.5 and ax > vx + 2]
        if right_refs:
            max_w = round(min(right_refs) - vx - 6.0, 2)
        else:
            max_w = round(563.0 - vx - 4.0, 2)
        spec["max_width"] = max(40.0, max_w)
        positions[field] = spec
        defaults_all.update(dflt)

    if seal_code_pos:
        sx, sy, ssize = seal_code_pos
        positions["印章验证码"] = {"x": round(sx, 2), "y": round(sy, 2), "size": round(ssize, 2),
                                     "font": "times", "max_width": 60}

    # 保存底版 PDF（子集化字体）
    out.subset_fonts()
    out_bg.parent.mkdir(parents=True, exist_ok=True)
    out.save(out_bg, garbage=4, deflate=True)
    out.close()
    src.close()

    mappings = {
        "对方户名": "对方户名",
        "对方账号": "对方账号",
        "对方开户行": "对方开户行",
        "本方户名": "公共:本方户名",
        "本方账号": "公共:本方账号",
        "本方开户行": "公共:本方开户行",
        "转入金额": "转入金额",
        "转出金额": "转出金额",
        "金额": "金额",
        "时间戳": "时间戳",
    }
    routing_rules, routing_fallback = _routing_for_name(name)
    cfg = {
        "name": name,
        "kind": "receipt",
        "engine": "pdf",
        "company": "招商银行",
        "category": "回单凭证",
        "direction": "",
        "workbook": "",
        "required": ["交易日期", "交易金额小写"],
        "fields": {},
        "mappings": mappings,
        "mappings_confirmed": True,
        "transforms": {},
        "field_aliases": {
            "交易日期": ["记账日期", "交易时间"],
            "对方户名": ["交易对手名称", "对方单位名称"],
            "交易金额": ["发生额", "交易发生额"],
            "票据号": ["凭证号码", "业务参考号"],
        },
        "routing": routing_rules,
        "routing_fallback": routing_fallback,
        "pdf": {
            "background": f"pdf_bg/{out_bg.name}",
            "page_width": 595,
            "page_height": 842,
            "default_direction": default_direction,
            "defaults": defaults_all,
            "positions": positions,
        },
    }
    return cfg


def full_span_text(span) -> str:
    return "".join(c["c"] for c in span.get("chars", []))


def build_statement(src_pdf: Path, out_bg: Path, name: str):
    src = fitz.open(src_pdf)
    page = src[0]
    out = fitz.open()
    opage = out.new_page(width=page.rect.width, height=page.rect.height)

    spans = []
    for b in page.get_text("rawdict")["blocks"]:
        for line in b.get("lines", []):
            for s in line["spans"]:
                if s.get("chars"):
                    spans.append(s)

    def draw_at_exact(text_target: str, new_text: str = None, prefix_only: str = None):
        for s in spans:
            txt = full_span_text(s)
            if txt.strip() == text_target or txt.strip().startswith(text_target + ":"):
                if prefix_only is not None:
                    label = prefix_only
                    val_offset = text_target.index(":") + 1 if ":" in text_target else len(label)
                    # 找到第 val_offset 个非空格字符的 origin 作为值起点
                    chars = [c for c in s["chars"] if not c["c"].isspace()]
                    vx = chars[val_offset]["origin"][0] if val_offset < len(chars) else s["origin"][0] + text_width(label, "song", s["size"])
                    font_kind = "times" if "Times" in s["font"] else "song"
                    if font_kind == "times":
                        _insert_times(opage, s["origin"][0], s["origin"][1], label, s["size"],
                                      color=(1, 0, 0) if s["color"] == 16711680 else (0, 0, 0))
                    else:
                        _insert_song(opage, s["origin"][0], s["origin"][1], label, s["size"])
                    return vx
                fkind = "times" if "Times" in s["font"] else "song"
                out_text = new_text if new_text is not None else text_target
                rgb = tuple(int(v) / 255 for v in fitz.sRGB_to_rgb(s["color"])) if s.get("color") else (0, 0, 0)
                if fkind == "times":
                    _insert_times(opage, s["origin"][0], s["origin"][1], out_text, s["size"], color=rgb)
                else:
                    _insert_song(opage, s["origin"][0], s["origin"][1], out_text, s["size"], color=rgb)
                return None
        raise ValueError(f"对账单底版找不到静态文字：{text_target}")

    # 标题、英文副标题与固定标签（不含样本账号/户名/银行名）
    draw_at_exact("账务明细清单")
    draw_at_exact("Statement Of Account")
    bank_vx = draw_at_exact("开户银行:北京朝外大街支行", prefix_only="开户银行:")
    draw_at_exact("A/C Opening Bank")
    draw_at_exact("账单所属期间:")
    draw_at_exact("Statement Covered Period")
    acct_vx = draw_at_exact("账号:")
    acct_vx = 57.0
    draw_at_exact("A/C No.")
    draw_at_exact("货币:人民币")
    draw_at_exact("Currency")
    name_vx = draw_at_exact("账户名称:北京德风新征程科技股份有限公司", prefix_only="账户名称:")
    draw_at_exact("Account Name")

    # 红色横线 y=62
    for d in page.get_drawings():
        r = d["rect"]
        if d.get("color") == (1.0, 0.0, 0.0) and r.width > 500:
            opage.draw_line((r.x0, r.y0), (r.x1, r.y0), color=(1, 0, 0), width=d.get("width") or 0.75)

    out.subset_fonts()
    out_bg.parent.mkdir(parents=True, exist_ok=True)
    out.save(out_bg, garbage=4, deflate=True)
    out.close()
    src.close()

    # 更新 pdf_template 中的表头坐标读取配置值（写进 JSON 便于查看/修改）
    cfg = {
        "name": name,
        "kind": "statement",
        "engine": "pdf",
        "company": "招商银行",
        "category": "银行对账单",
        "workbook": "",
        "required": [],
        "fields": {},
        "mappings": {
            "日期": "交易日期",
            "业务类型": "业务类型",
            "票据号": "票据号",
            "摘要": "摘要",
            "交易金额": "借方/贷方金额",
            "余额": "余额",
            "对手户名": "对手户名",
            "开户银行": "公共:本方开户行",
            "账号": "公共:本方账号",
            "账户名称": "公共:本方户名",
        },
        "mappings_confirmed": True,
        "transforms": {},
        "field_aliases": {
            "交易日期": ["记账日期", "交易时间"],
            "对方户名": ["交易对手名称", "对方单位名称"],
            "交易金额": ["发生额", "交易发生额"],
            "票据号": ["凭证号码", "业务参考号"],
        },
        "routing": routing_rules,
        "routing_fallback": routing_fallback,
        "pdf": {
            "background": f"pdf_bg/{out_bg.name}",
            "page_width": 595,
            "page_height": 842,
            "bank_signature": "招商银行股份有限公司",
            "header_coords": {
                "bank_name": [77.0, 51.5],
                "period": [563.0, 51.5],
                "account_no": [57.0, 73.5],
                "account_name": [77.0, 93.5],
            },
            "header_fields": [
                {"field": "开户银行", "source": "公共:本方开户行", "default": ""},
                {"field": "账号", "source": "公共:本方账号", "default": ""},
                {"field": "账户名称", "source": "公共:本方户名", "default": ""},
                {"field": "账单所属期间", "source": "", "default": ""},
                {"field": "期初余额", "source": "", "default": ""},
                {"field": "打印时间", "source": "", "default": ""},
            ],
            "table": {
                "rows_per_page": 30,
                "first_row_baseline": 138.75,
                "row_pitch": 19.0,
                "header_top_y": 105.5,
                "header_bottom_y": 125.5,
                "fixed_col_x": [32.0, 63.86, 112.71, 165.81],
                "right_edge": 563.0,
                "columns": [
                    {"key": "日期", "header": "日期", "sub": "Date", "align": "center"},
                    {"key": "业务类型", "header": "业务类型", "sub": "Business Type", "align": "center"},
                    {"key": "票据号", "header": "票据号", "sub": "Bill No.", "align": "center"},
                    {"key": "摘要", "header": "摘要", "sub": "Description", "align": "center"},
                    {"key": "交易金额", "header": "借方/贷方金额", "sub": "Debit/Credit Amount", "align": "right"},
                    {"key": "余额", "header": "余额", "sub": "Balance", "align": "right"},
                    {"key": "对手户名", "header": "对手户名", "sub": "Counterparty Account Name", "align": "center"},
                ],
            },
        },
    }
    return cfg


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--src", default=r"C:\Users\111\Desktop\单据")
    args = parser.parse_args()
    src_dir = Path(args.src)
    tpl_dir = ROOT / "templates"
    bg_dir = tpl_dir / "pdf_bg"
    bg_dir.mkdir(parents=True, exist_ok=True)

    for filename, json_name, name, direction, bg_name in RECEIPT_FILES:
        cfg = build_receipt(src_dir / filename, bg_dir / bg_name, name, direction)
        (tpl_dir / json_name).write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"OK {json_name}: {len(cfg['pdf']['positions'])} 个坐标字段 -> templates/pdf_bg/{bg_name}")

    st_cfg = build_statement(src_dir / "招行对账单.pdf", bg_dir / "招行-账务明细清单.pdf", "招行-账务明细清单")
    (tpl_dir / "招行-账务明细清单.json").write_text(json.dumps(st_cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"OK 招行-账务明细清单.json: 7 列多页对账单 -> templates/pdf_bg/招行-账务明细清单.pdf")


if __name__ == "__main__":
    main()
