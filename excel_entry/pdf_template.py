"""PDF 原稿坐标模板引擎：以去除印章与样本值后的 PDF 底版为基础，按精确坐标回填字段。

设计原则：
- 静态标签、标题、Logo、边框与线条直接固化在底版 PDF 中，位置与原稿像素级一致；
- 字段值按原稿字符基线原点 (x, y)、原字号（如 8.47pt / 7.62pt）、原字体（宋体 / Times New Roman）写入；
- 过长的可变文本仅在超出可用宽度时等比缩小字号（可配 min_size 下限），正常长度保持原字号；
- 不经过 Excel/WPS 中转，直接用 PyMuPDF 生成矢量 PDF 并子集化嵌入字体，速度快、文件小。
"""
from __future__ import annotations

from datetime import datetime, date
from decimal import Decimal, InvalidOperation
import os
from pathlib import Path
import re

import pymupdf as fitz

from .domain import money, uppercase_money, unique_file, build_export_name


_FONT_CACHE: dict[tuple[str, str], fitz.Font] = {}
_BG_BYTES_CACHE: dict[tuple[str, float, int], bytes] = {}


def is_pdf_template(config: dict | None) -> bool:
    return isinstance(config, dict) and config.get("engine") == "pdf"


def is_pdf_statement(config: dict | None) -> bool:
    return is_pdf_template(config) and config.get("kind") == "statement"


def windows_fonts_dir() -> Path:
    return Path(os.environ.get("WINDIR") or r"C:\Windows") / "Fonts"


def font_file_path(kind: str) -> Path:
    fonts_dir = windows_fonts_dir()
    candidates = {
        "song": ("simsun.ttc", "simsun.ttf", "simfang.ttf"),
        "times": ("times.ttf", "timesnewroman.ttf", "simsun.ttc"),
        "times_bold": ("timesbd.ttf", "timesnewromanbd.ttf", "times.ttf"),
    }.get(kind, ("simsun.ttc", "times.ttf"))
    for name in candidates:
        candidate = fonts_dir / name
        if candidate.is_file():
            return candidate
    # 兜底：让 PyMuPDF 抛出清晰错误前返回一个可能存在的路径
    return fonts_dir / candidates[0]


# 注意：必须与底版 PDF 中静态标签使用的字体资源名区分，否则 insert_font 会复用只含标签字形的子集字体导致数值变空白
_FONT_RESOURCE_NAMES = {"song": "F_FillSong", "times": "F_FillTimes", "times_bold": "F_FillTimesB"}


def _measure_font(kind: str) -> fitz.Font:
    key = ("song" if kind not in ("times", "times_bold") else kind, "metric")
    if key not in _FONT_CACHE:
        path = str(font_file_path(key[0]))
        _FONT_CACHE[key] = fitz.Font(fontfile=path)
    return _FONT_CACHE[key]


def text_width(text: str, kind: str, size: float) -> float:
    if not text:
        return 0.0
    return _measure_font(kind).text_length(str(text), fontsize=float(size))


def resolve_pdf_field_file(config: dict, template_path) -> Path:
    """兼容传入模板 JSON 路径或底版 PDF 路径，定位底版 PDF。"""
    path = Path(template_path)
    bg_rel = (config.get("pdf") or {}).get("background", "")
    if bg_rel:
        candidate = (path.parent / bg_rel).resolve() if path.suffix.lower() == ".json" else (path.parent / bg_rel).resolve()
        if candidate.is_file():
            return candidate
        if path.name == Path(bg_rel).name and path.is_file():
            return path
    if path.suffix.lower() == ".pdf" and path.is_file():
        return path
    raise ValueError(f"PDF 模板底图不存在：{bg_rel or template_path}")


def validate_pdf_config(config: dict, json_path: Path) -> Path:
    pdf = config.get("pdf")
    if not isinstance(pdf, dict) or not pdf.get("background"):
        raise ValueError("PDF 模板缺少 pdf.background 底图配置")
    bg_path = (json_path.parent / pdf["background"]).resolve()
    if not bg_path.is_file():
        raise ValueError(f"PDF 模板底图不存在：{pdf['background']}")
    try:
        doc = fitz.open(bg_path)
        try:
            if len(doc) < 1:
                raise ValueError("PDF 模板底图没有页面")
            first_w, first_h = doc[0].rect.width, doc[0].rect.height
        finally:
            doc.close()
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"PDF 模板底图无法打开：{exc}") from exc
    pdf.setdefault("page_width", first_w)
    pdf.setdefault("page_height", first_h)

    kind = config.get("kind")
    if kind == "statement":
        table = pdf.get("table")
        if not isinstance(table, dict) or not isinstance(table.get("columns"), list) or not table["columns"]:
            raise ValueError("对账单 PDF 模板缺少 pdf.table.columns 列配置")
        for col in table["columns"]:
            if not str(col.get("key") or "").strip():
                raise ValueError("对账单列配置缺少 key 字段名")
        for hkey, pair in (pdf.get("header_coords") or {}).items():
            if not isinstance(pair, (list, tuple)) or len(pair) != 2:
                raise ValueError(f"对账单表头坐标 header_coords.{hkey} 必须是 [x, y]")
    else:
        positions = pdf.get("positions")
        if not isinstance(positions, dict) or not positions:
            raise ValueError("回单 PDF 模板缺少 pdf.positions 字段位置配置")
        for field, spec in positions.items():
            if not isinstance(spec, dict) or "x" not in spec or "y" not in spec:
                raise ValueError(f"字段 {field} 缺少页面 x/y 坐标")
            for axis in ("x", "y"):
                val = float(spec[axis])
                if val < -10 or val > float(pdf["page_width"]) * 2:
                    raise ValueError(f"字段 {field} 的 {axis} 坐标超出页面范围")
    return bg_path


# ---------------------------------------------------------------------------
# 值解析与转换
# ---------------------------------------------------------------------------

def _to_decimal_or_none(value) -> Decimal | None:
    if value is None or str(value).strip() == "":
        return None
    try:
        d = Decimal(str(value).replace(",", "").replace("，", "").replace("CNY", "").strip())
        if d.is_finite():
            return d
    except InvalidOperation:
        pass
    return None


def _parse_date_parts(raw: str) -> tuple[int, int, int] | None:
    text = str(raw or "").strip()
    m = re.search(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})", text)
    if m:
        return int(m.group(1)), int(m.group(2)), int(m.group(3))
    m = re.search(r"(?<!\d)((?:19|20)\d{2})(\d{2})(\d{2})(?!\d)", text)
    if m:
        return int(m.group(1)), int(m.group(2)), int(m.group(3))
    return None


def format_pdf_value(value, transform: str = "") -> str:
    if value is None:
        return ""
    text = str(value).strip() if not isinstance(value, Decimal) else str(value)
    if transform in ("", "raw", None):
        if isinstance(value, Decimal):
            return f"{value:,.2f}" if value != value.to_integral() else f"{value:,}"
        return text
    if transform == "cny_lower":
        # CNY 前缀 + 千分位两位小数，如 CNY819,000.00
        cleaned = text.upper().replace("CNY", "").strip()
        neg = cleaned.startswith("-")
        cleaned = cleaned.lstrip("+-")
        d = _to_decimal_or_none(cleaned)
        if d is None:
            return text
        return f"{'-' if neg else ''}CNY{d:,.2f}"
    if transform == "cny_upper":
        d = _to_decimal_or_none(text)
        if d is None:
            return text if text.startswith("人民币") else f"人民币{text}" if text else ""
        return f"人民币{uppercase_money(abs(d))}"
    if transform == "date_cn":
        parts = _parse_date_parts(text)
        if not parts:
            return text
        y, m, d = parts
        return f"{y}年{m:02d}月{d:02d}日"
    if transform == "ymd_compact":
        parts = _parse_date_parts(text)
        if not parts:
            return text
        y, m, d = parts
        return f"{y:04d}{m:02d}{d:02d}"
    if transform == "date_range_compact":
        nums = re.findall(r"\d{4}\D?\d{1,2}\D?\d{1,2}", text)
        if len(nums) >= 2:
            a = _parse_date_parts(nums[0])
            b = _parse_date_parts(nums[1])
            if a and b:
                return f"{a[0]:04d}{a[1]:02d}{a[2]:02d}-{b[0]:04d}{b[1]:02d}{b[2]:02d}"
        return text
    if transform == "datetime_slash":
        m = re.search(r"(\d{4})\D(\d{1,2})\D(\d{1,2})[ T日]*(\d{1,2}):(\d{2})(?::(\d{2}))?", text)
        if m:
            y, mo, da, h, mi, se = m.groups()
            return f"{int(y):04d}/{int(mo):02d}/{int(da):02d} {int(h):02d}:{mi}:{se or '00'}"
        return text
    if transform == "amount_signed":
        d = _to_decimal_or_none(text)
        if d is None:
            return text
        return f"{d:,.2f}"
    if transform == "money_plain":
        d = _to_decimal_or_none(text)
        return f"{d:,.2f}" if d is not None else text
    if transform == "rate_percent":
        if not text:
            return ""
        return text if text.endswith("%") else f"{text}%"
    if transform == "rate_percent_zero":
        return "0%" if not text else (text if text.endswith("%") else f"{text}%")
    return text


# 常用源列别名：用户导入不同命名习惯的银行流水时自动兜底匹配
FIELD_ALIASES = {
    "交易日期": ("交易日期", "交易时间", "记账日期", "交易日", "日期", "时间戳"),
    "回单编号": ("回单编号", "电子回单号码", "回单号码", "回单号"),
    "交易流水": ("交易流水", "交易流水号", "流水号", "核心流水号"),
    "业务编号": ("业务编号", "业务参考号"),
    "业务参考号": ("业务参考号", "参考号"),
    "交易摘要": ("交易摘要", "摘要", "用途", "附言"),
    "摘要": ("摘要", "交易摘要", "用途", "附言"),
    "业务种类": ("业务种类", "业务类型"),
    "业务类型": ("业务类型", "回单类型", "业务种类"),
    "附言": ("附言", "用途", "摘要"),
    "备注": ("备注", "附言", "摘要"),
    "印章验证码": ("印章验证码", "验证码", "回单验证码"),
    "打印时间": ("打印时间", "记账时间"),
    "计息期间": ("计息期间", "计息起止日期"),
    "计息积数": ("计息积数", "积数"),
    "利率": ("利率", "年利率"),
    "利息": ("利息", "结息金额"),
    "税率": ("税率",),
    "利息税": ("利息税", "税额"),
    # 对账单 7 列
    "票据号": ("票据号", "票据号码", "凭证号", "业务参考号"),
    "交易金额": ("借方/贷方金额", "交易金额", "发生额", "金额", "借贷金额"),
    "余额": ("余额", "账户余额", "期末余额"),
    "对手户名": ("对手户名", "对方户名", "对方单位", "对方名称", "交易对手"),
    # 银行流水常见收付/金额列别名（用于 mappings 指定 source 或同名列兜底）
    "对方户名": ("对方户名", "对手户名", "对方名称", "对方单位", "交易对手", "对手名称"),
    "对方账号": ("对方账号", "对手账号", "对方帐号", "对手帐号", "对方账户"),
    "对方开户行": ("对方开户行", "对手开户行", "对方开户银行", "对方开户行名称", "对方银行"),
    "本方户名": ("本方户名", "本方名称", "本单位户名"),
    "本方账号": ("本方账号", "本方帐号", "账号", "本方账户"),
    "本方开户行": ("本方开户行", "本方开户银行", "开户行"),
    "金额": ("金额", "交易金额", "交易金额小写", "发生额", "借贷金额", "借方/贷方金额"),
    "交易金额小写": ("交易金额小写", "交易金额", "金额", "发生额", "借方/贷方金额"),
    "转入金额": ("转入金额", "贷方金额", "贷方发生额", "收入金额"),
    "转出金额": ("转出金额", "借方金额", "借方发生额", "支出金额"),
    "付款人户名": ("付款人户名", "付款方户名", "付款人名称", "付款单位", "付款方名称"),
    "收款人户名": ("收款人户名", "收款方户名", "收款人名称", "收款单位", "收款方名称"),
    "付款人账号": ("付款人账号", "付款方账号", "付款人帐号"),
    "收款人账号": ("收款人账号", "收款方账号", "收款人帐号"),
    "付款人开户行": ("付款人开户行", "付款方开户行", "付款人开户银行"),
    "收款人开户行": ("收款人开户行", "收款方开户行", "收款人开户银行"),
    "交易类型": ("交易类型", "业务类型", "业务种类", "交易类别"),
}


def _lookup_with_aliases(record, target: str, aliases: dict | None = None) -> str:
    """按「精确同名 → 客户方案自定义别名 field_aliases → 内置通用别名」顺序查找源列值。"""
    if not hasattr(record, "text"):
        return ""
    val = record.text(target)
    if str(val or "").strip():
        return str(val)
    extra = []
    if isinstance(aliases, dict):
        raw_extra = aliases.get(target) or ()
        extra = [raw_extra] if isinstance(raw_extra, str) else list(raw_extra)
    for alias in (*extra, *FIELD_ALIASES.get(target, ())):
        if alias and alias in record.fields:
            av = record.text(alias)
            if str(av or "").strip():
                return str(av)
    return ""


def _resolve_source(source: str, values: dict, common: dict, record=None, aliases: dict | None = None) -> str:
    if not source:
        return ""
    if source.startswith("公共:"):
        return str(common.get(source[3:], "") or "")
    if source.startswith("固定:"):
        return source[3:]
    if source in values and values[source] is not None and str(values[source]).strip() != "":
        return str(values[source]) if not isinstance(values[source], Decimal) else str(values[source])
    if record is not None:
        return _lookup_with_aliases(record, source, aliases)
    return ""


def _field_font_kind(text: str, spec_font: str = "") -> str:
    if spec_font:
        return spec_font
    # 纯 ASCII 数字/英文用 Times 与银行原版一致；含中文用宋体
    return "song" if re.search(r"[一-鿿＀-￯]", text) else "times"


def draw_text(page, x: float, y: float, text: str, *, size: float = 8.47, font: str = "song",
              align: str = "left", max_width: float | None = None, min_size: float | None = None,
              color=(0, 0, 0)):
    """在给定基线坐标绘制文字；align 的 x 含义分别为左边缘(left)、中心(center)、右边缘(right)。"""
    text = "" if text is None else str(text)
    if not text:
        return 0.0
    kind = font if font in ("song", "times", "times_bold") else _field_font_kind(text, "")
    actual_size = float(size)
    width = text_width(text, kind, actual_size)
    if max_width and width > max_width and width > 0:
        lower = float(min_size) if min_size else round(actual_size * 0.62, 2)
        actual_size = max(lower, actual_size * max_width / width)
        width = text_width(text, kind, actual_size)
        if width > max_width and width > 0:
            # 下限仍放不下时进一步微缩到刚好放下（设绝对下限避免不可读）
            hard_min = max(4.5, lower * 0.85)
            actual_size = max(hard_min, actual_size * max_width / width)
            width = text_width(text, kind, actual_size)
    if align == "center":
        dx = x - width / 2
    elif align == "right":
        dx = x - width
    else:
        dx = x
    fontname = _FONT_RESOURCE_NAMES.get(kind, "F_Song")
    page.insert_font(fontname=fontname, fontfile=str(font_file_path(kind)))
    page.insert_text((round(dx, 3), round(float(y), 3)), text,
                     fontname=fontname, fontsize=round(actual_size, 3), color=color)
    return width


def _bg_bytes(bg_path: Path) -> bytes:
    bg_path = Path(bg_path)
    st = bg_path.stat()
    key = (str(bg_path.resolve()), st.st_mtime, st.st_size)
    if key not in _BG_BYTES_CACHE:
        _BG_BYTES_CACHE.clear()
        _BG_BYTES_CACHE[key] = bg_path.read_bytes()
    return _BG_BYTES_CACHE[key]


def _open_bg(bg_path: Path) -> fitz.Document:
    return fitz.open(stream=_bg_bytes(bg_path), filetype="pdf")


def receipt_position_value(field: str, spec: dict, values: dict, record, common: dict, defaults: dict,
                           aliases: dict | None = None) -> str:
    source = spec.get("source")
    raw = ""
    if source:
        raw = _resolve_source(str(source), values, common, record, aliases)
    elif field in values and values[field] not in (None, ""):
        raw = str(values[field])
    if str(raw).strip() == "" and field in defaults:
        raw = defaults[field]
    if str(raw).strip() == "":
        raw = _lookup_with_aliases(record, field, aliases)
    transform = spec.get("transform") or ""
    if field == "打印时间" and not str(raw).strip() and spec.get("auto_now", True):
        return datetime.now().strftime("%Y/%m/%d %H:%M:%S")
    if str(raw).strip() == "":
        return ""
    return format_pdf_value(raw, transform)


def _bank_record_signals(record, aliases: dict | None = None) -> dict:
    def _first(keys):
        for k in keys:
            v = _lookup_with_aliases(record, k, aliases)
            if str(v or "").strip():
                return str(v).strip()
        return ""

    btype = _first(("业务类型", "交易类型", "业务种类", "交易类别"))
    summary = _first(("交易摘要", "摘要", "用途", "附言"))
    extra = _first(("交易渠道", "渠道", "附言", "备注"))
    combined = f"{btype} {summary} {extra}".strip()

    direction = record.direction if getattr(record, "direction", "") in ("汇入", "汇出") else ""
    if not direction:
        inc = _to_decimal_or_none(_lookup_with_aliases(record, "转入金额", aliases))
        out = _to_decimal_or_none(_lookup_with_aliases(record, "转出金额", aliases))
        if inc is not None and inc > 0 and (out is None or out == 0):
            direction = "汇入"
        elif out is not None and out > 0 and (inc is None or inc == 0):
            direction = "汇出"
        else:
            signed = _to_decimal_or_none(_lookup_with_aliases(record, "交易金额", aliases))
            if signed is not None and signed != 0:
                direction = "汇入" if signed > 0 else "汇出"
    return {"btype": btype, "summary": summary, "extra": extra,
            "combined": combined, "direction": direction}


def _normalize_route_rules(config: dict) -> list[dict]:
    """把模板的 routing（dict 或 list）与简写 match_keywords 统一转成规则列表。"""
    raw = config.get("routing")
    rules = []
    if isinstance(raw, list):
        rules = [dict(r) for r in raw if isinstance(r, dict) and r.get("enabled", True)]
    elif isinstance(raw, dict):
        if raw.get("enabled", True):
            if isinstance(raw.get("rules"), list):
                rules = [dict(r) for r in raw["rules"] if isinstance(r, dict) and r.get("enabled", True)]
            else:
                rules = [dict(raw)]
    elif config.get("match_keywords"):
        rules = [{"priority": 50, "any": list(config["match_keywords"])}]
    for r in rules:
        r.setdefault("priority", 50)
    return rules


def _rule_matches(rule: dict, signals: dict) -> bool:
    field_name = str(rule.get("field") or "")
    haystack = signals[field_name] if field_name in ("btype", "summary", "extra") else signals["combined"]
    if rule.get("any"):
        kws = rule["any"] if isinstance(rule["any"], list) else [rule["any"]]
        if not any(str(k) in haystack for k in kws if str(k)):
            return False
    if rule.get("all"):
        kws = rule["all"] if isinstance(rule["all"], list) else [rule["all"]]
        if not all(str(k) in haystack for k in kws if str(k)):
            return False
    if rule.get("direction") and signals["direction"] != rule["direction"]:
        return False
    if rule.get("direction_not") and signals["direction"] == rule["direction_not"]:
        return False
    if rule.get("equals_btype"):
        eb = rule["equals_btype"]
        values = eb if isinstance(eb, list) else [eb]
        if signals["btype"] not in values:
            return False
    return True


def bank_route_template_name(record, template_configs, company: str = "") -> str:
    """按模板 JSON 中的 `routing` 规则把一条流水路由到对应回单模板；无把握匹配返回 ""。

    规则完全由配置驱动，代码不写死任何银行/业务关键字：
      "routing": [{"priority": 90, "any": ["结息", "利息"], "field": "combined(默认)|btype|summary",
                    "direction": "汇入(可选)", "direction_not": "汇出(可选)"}]
    兼容简写 `"match_keywords": [...]`；设 `"routing_fallback": true` 的模板可在规则未命中时按
    `pdf.default_direction`（或 `routing.fallback_direction`）做方向兜底。`company` 限定只匹配同一公司模板。
    """
    pdf_receipts = [c for c in (template_configs or [])
                    if is_pdf_template(c) and c.get("kind") == "receipt"]
    if company:
        pdf_receipts = [c for c in pdf_receipts if (c.get("company") or "") == company]
    if not pdf_receipts:
        return ""

    merged_aliases: dict = {}
    for c in pdf_receipts:
        for key, val in (c.get("field_aliases") or {}).items():
            bucket = merged_aliases.setdefault(key, [])
            for item in ([val] if isinstance(val, str) else list(val or [])):
                if item not in bucket:
                    bucket.append(item)
    signals = _bank_record_signals(record, merged_aliases)

    scored: list[tuple[int, int, int, dict]] = []
    for order, c in enumerate(pdf_receipts):
        rules = _normalize_route_rules(c)
        best = None
        for r in rules:
            if _rule_matches(r, signals):
                kws = r.get("any") or r.get("all") or [""]
                max_kw = max((len(str(k)) for k in (kws if isinstance(kws, list) else [kws])), default=0)
                prio = int(r.get("priority", 50))
                # 先比 priority，再比最长命中关键词长度，最后按配置顺序
                cand = (prio, max_kw, -order, c)
                if best is None or cand[:3] > best[:3]:
                    best = cand
        if best is not None:
            scored.append(best)
    if scored:
        scored.sort(key=lambda item: item[:3], reverse=True)
        return scored[0][3]["name"]

    # 方向兜底：仅对显式声明 routing_fallback=true 的模板生效
    direction = signals["direction"]
    if direction:
        for c in pdf_receipts:
            if c.get("routing_fallback") and c.get("pdf", {}).get("default_direction") == direction:
                return c["name"]
    return ""


def validate_pdf_record(record, config, common):
    """PDF 模板（回单 / 对账单）的记录校验与展示值计算。"""
    mappings = config.get("mappings", {})
    if not config.get("mappings_confirmed"):
        return "", {}, ["模板字段对应尚未确认：请先点击主界面的“字段对应”并确认保存"]
    common = common or {}
    pdf_cfg = config.get("pdf") or {}
    defaults = pdf_cfg.get("defaults") or {}
    aliases = config.get("field_aliases") or {}

    for target, source in mappings.items():
        if not source or source.startswith(("公共:", "固定:")):
            continue
        value = record.fields.get(source)
        if value and source not in record.edits and source not in record.confirmed:
            if value.state not in ("ok", "blank"):
                issues = [f"{target}：来源{value.state}，需修改或确认"]
                return "", {}, issues

    if is_pdf_statement(config):
        values = {}
        for col in (pdf_cfg.get("table") or {}).get("columns", []):
            key = col["key"]
            raw = ""
            src = mappings.get(key, "")
            if src:
                raw = _resolve_source(src, {}, common)
                # mapped_values 的解析（支持公共/固定/源列）
                from .domain import mapped_values as _mv
                raw = _mv(record, {key: src}, common).get(key, "")
            if str(raw).strip() == "":
                raw = _lookup_with_aliases(record, key, aliases)
            values[key] = raw
        amount = _statement_row_amount(values)
        direction = ""
        if amount is not None:
            values["金额"] = abs(amount)
            direction = "汇出" if amount < 0 else ("汇入" if amount > 0 else "表单")
        else:
            values["金额"] = ""
            direction = "表单"
        issues = []
        for field in config.get("required", []):
            if values.get(field) in (None, ""):
                issues.append(f"缺少必填字段：{field}")
        return direction, values, list(dict.fromkeys(issues))

    # PDF 回单：方向与金额推导（支持 转入/转出 映射或 金额 映射 + 模板默认方向）
    from .domain import mapped_values as _mv
    values = _mv(record, mappings, common)
    issues = []

    def _safe_money(v):
        if v is None or str(v).strip() == "":
            return None
        try:
            return money(str(v))
        except ValueError as exc:
            issues.append(str(exc))
            return None

    incoming = _safe_money(values.get("转入金额"))
    outgoing = _safe_money(values.get("转出金额"))
    inferred = "汇入" if incoming is not None and incoming > 0 and not outgoing else (
        "汇出" if outgoing is not None and outgoing > 0 and not incoming else "")
    direction = record.direction if record.direction_confirmed and record.direction else (
        inferred or str(pdf_cfg.get("default_direction") or ""))
    amount = incoming if direction == "汇入" and incoming is not None else (
        outgoing if direction == "汇出" and outgoing is not None else None)
    if amount is None:
        amount = _safe_money(values.get("金额"))
        if amount is None:
            # 兜底源列中的金额字段（如 交易金额/发生额）
            fallback_amt = _lookup_with_aliases(record, "交易金额", aliases)
            d_amt = _to_decimal_or_none(fallback_amt)
            if d_amt is not None:
                amount = abs(d_amt)
                if not direction:
                    direction = "汇出" if d_amt < 0 else "汇入"
    if direction not in ("汇入", "汇出"):
        direction = "汇入"
        if not incoming and not outgoing and amount is None:
            issues.append("请确认收付款方向（金额为空或无法识别）")
    if amount is None:
        issues.append("缺少金额")
    else:
        values["金额"] = abs(amount)
        values["金额大写"] = uppercase_money(abs(amount))

    values["方向"] = direction
    for side in ("付款人", "收款人"):
        own = (side == "收款人") == (direction == "汇入")
        prefix = "本方" if own else "对方"
        for suffix in ("户名", "账号", "开户行", "开户行号"):
            values[f"{side}{suffix}"] = str(values.get(prefix + suffix) or "")
        # 本方/对方缺失时回退读源 Excel 同名列（如 收款人户名 / 收款人）
        for suffix in ("户名", "账号", "开户行"):
            if not values[f"{side}{suffix}"]:
                fallback_val = _lookup_with_aliases(record, f"{side}{suffix}", aliases) or (
                    record.text(f"{side}") if hasattr(record, "text") and f"{side}" in record.fields else "")
                values[f"{side}{suffix}"] = fallback_val

    for field, spec in pdf_cfg.get("positions", {}).items():
        # 字段对应弹窗中显式配置的 mappings[field] 优先于 positions 里的默认 source
        msrc = mappings.get(field, "")
        eff_spec = {**spec, "source": msrc} if msrc else spec
        text = receipt_position_value(field, eff_spec, values, record, common, defaults, aliases)
        values[field] = text
    for field in config.get("required", []):
        if values.get(field) in (None, ""):
            issues.append(f"缺少必填字段：{field}")
    return direction, values, list(dict.fromkeys(issues))


# ---------------------------------------------------------------------------
# 回单 PDF 渲染
# ---------------------------------------------------------------------------

def render_pdf_receipt(record, config: dict, bg_path: Path, common: dict, dest: Path) -> Path:
    direction, values, issues = validate_pdf_record(record, config, common)
    if issues:
        raise ValueError("；".join(issues))
    pdf_cfg = config["pdf"]
    positions = pdf_cfg.get("positions", {})
    doc = _open_bg(bg_path)
    try:
        page = doc[0]
        for field, spec in positions.items():
            text = values.get(field, "")
            if not text:
                continue
            fsize = float(spec.get("size", 8.47))
            draw_text(page, float(spec["x"]), float(spec["y"]), text,
                      size=fsize, font=spec.get("font", "song"),
                      align=spec.get("align", "left"),
                      max_width=float(spec["max_width"]) if spec.get("max_width") else None,
                      min_size=float(spec["min_size"]) if spec.get("min_size") else None)
        doc.subset_fonts()
        dest = Path(dest)
        dest.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(dest), garbage=4, deflate=True)
    finally:
        doc.close()
    return dest


def export_pdf_receipt(record, config, bg_path, directory, common, index, pattern=None):
    direction, values, issues = validate_pdf_record(record, config, common)
    if issues:
        raise ValueError("；".join(issues))
    values["方向"] = direction
    stem = (build_export_name(pattern, values, direction, record, index, config)
            if pattern else f"{index:03d}_{direction}_{record.id[:8]}")
    destination = unique_file(Path(directory), stem, suffix=".pdf")
    try:
        return render_pdf_receipt(record, config, bg_path, common, destination)
    except Exception:
        destination.unlink(missing_ok=True)
        raise


# ---------------------------------------------------------------------------
# 对账单（账务明细清单）多页渲染
# ---------------------------------------------------------------------------

def _statement_row_amount(row_values: dict) -> Decimal | None:
    # 优先 转入/转出 金额
    inc = _to_decimal_or_none(row_values.get("转入金额"))
    out = _to_decimal_or_none(row_values.get("转出金额"))
    if inc is not None and inc != 0:
        return abs(inc)
    if out is not None and out != 0:
        return -abs(out)
    raw = str(row_values.get("交易金额", "") or "").strip()
    if not raw:
        return None
    return _to_decimal_or_none(raw)


def _statement_cell_text(row: dict, col_spec: dict) -> str:
    key = col_spec["key"]
    val = row.get(key, "")
    fmt = col_spec.get("format", "")
    if key == "日期":
        return format_pdf_value(val, fmt or "ymd_compact")
    if key in ("交易金额", "金额"):
        d = _statement_row_amount(row)
        if d is None:
            return str(val or "")
        return f"{d:,.2f}"  # 正数不带 + 号，负数带 -，与原稿一致
    if key == "余额":
        d = _to_decimal_or_none(val)
        return f"{d:,.2f}" if d is not None else str(val or "")
    if fmt:
        return format_pdf_value(val, fmt)
    return "" if val is None else str(val)


def _wrap_two_lines(text: str, max_width: float, font: str, size: float) -> tuple[str, str]:
    """超长文本折成最多两行，尽量不在中间溢出列宽。"""
    if text_width(text, font, size) <= max_width:
        return text, ""
    # 简单按累计字宽切分
    lines = []
    cur = ""
    for ch in text:
        if text_width(cur + ch, font, size) <= max_width or not cur:
            cur += ch
        else:
            lines.append(cur)
            cur = ch
    if cur:
        lines.append(cur)
    if len(lines) <= 2:
        return lines[0], lines[1] if len(lines) > 1 else ""
    # 两行放不下则第一行按 45%、第二行按剩余，并缩小字号由 draw_text max_width 控制
    mid = max(1, len(text) // 2)
    return text[:mid], text[mid:]


def _statement_period(records, row_values_list, common) -> str:
    explicit = str(common.get("账单所属期间") or "").strip()
    if explicit:
        m = re.findall(r"\d{6,8}", explicit)
        if len(m) >= 2:
            return f"{m[0][:8]} {m[1][:8]}"
        return explicit
    dates = []
    for vals in row_values_list:
        parts = _parse_date_parts(vals.get("日期", ""))
        if parts:
            dates.append(f"{parts[0]:04d}{parts[1]:02d}{parts[2]:02d}")
    if dates:
        import calendar
        start_ym = min(dates)[:6]
        last_ym = max(dates)[:6]
        ly, lm = int(last_ym[:4]), int(last_ym[4:6])
        last_day = calendar.monthrange(ly, lm)[1]
        return f"{start_ym}01 {last_ym}{last_day:02d}"
    now = datetime.now()
    return f"{now.year}{now.month:02d}01 {now.year}{now.month:02d}30"


def build_statement_pages_data(records, config: dict, common: dict) -> tuple[list[dict], dict]:
    pdf_cfg = config["pdf"]
    table = pdf_cfg["table"]
    columns = table["columns"]
    mappings = config.get("mappings", {})
    from .domain import mapped_values as _mv

    active = [r for r in records if not getattr(r, "skipped", False)]
    if not active:
        raise ValueError("当前没有可导出的对账单明细记录")

    rows = []
    for r in active:
        mapped = _mv(r, mappings, common)
        row_vals = {}
        for col in columns:
            key = col["key"]
            raw = str(mapped.get(key, "") or "") if key in mappings else ""
            if not raw.strip():
                raw = _lookup_with_aliases(r, key, config.get("field_aliases"))
            row_vals[key] = raw
        for extra_key in ("转入金额", "转出金额"):
            if extra_key in mappings:
                row_vals[extra_key] = mapped.get(extra_key, "")
        row_vals["金额"] = ""
        rows.append(row_vals)

    # 每行金额与余额解析
    parsed_amounts: list[Decimal | None] = []
    parsed_balances: list[Decimal | None] = []
    for row_vals in rows:
        amt = _statement_row_amount(row_vals)
        bal = _to_decimal_or_none(row_vals.get("余额"))
        parsed_amounts.append(amt)
        parsed_balances.append(bal)

    per_page = int(table.get("rows_per_page", 30))
    total_rows = len(rows)
    total_pages = max(1, (total_rows + per_page - 1) // per_page)

    # 表头字段值：公共映射 -> 固定值 -> 自动推导
    header_cfg = {h["field"]: h for h in pdf_cfg.get("header_fields", [])}
    resolved_header = {}
    for field, hspec in header_cfg.items():
        src = mappings.get(field) or hspec.get("source") or ""
        val = ""
        if src.startswith("公共:"):
            val = str(common.get(src[3:], "") or "")
        elif src.startswith("固定:"):
            val = src[3:]
        elif src:
            # 任意记录同名列兜底（取第一条非空）
            for r in active:
                v = r.text(src)
                if str(v).strip():
                    val = str(v).strip()
                    break
        if not val:
            val = str(common.get(field) or hspec.get("default") or "")
        resolved_header[field] = val

    resolved_header["账单所属期间"] = resolved_header.get("账单所属期间") or _statement_period(active, rows, common)
    # 期初余额（第 1 页上页余额）：显式映射优先，否则 第一条余额 - 第一条发生额
    if not resolved_header.get("期初余额"):
        b0, a0 = parsed_balances[0], parsed_amounts[0]
        if b0 is not None and a0 is not None:
            resolved_header["期初余额"] = f"{b0 - a0:,.2f}"
        elif b0 is not None:
            resolved_header["期初余额"] = f"{b0:,.2f}"
    resolved_header["期末余额"] = next((f"{b:,.2f}" for b in reversed(parsed_balances) if b is not None), "")

    print_time = resolved_header.get("打印时间") or datetime.now().strftime("%Y年%m月%d日 %H时%M分")
    bank_signature = resolved_header.get("银行落款") or pdf_cfg.get("bank_signature", "招商银行股份有限公司")

    pages_out = []
    for pidx in range(total_pages):
        start = pidx * per_page
        chunk = rows[start:start + per_page]
        chunk_amts = parsed_amounts[start:start + per_page]
        chunk_bals = parsed_balances[start:start + per_page]
        if pidx == 0:
            prev_bal_text = resolved_header.get("期初余额", "")
        else:
            prev_non_null = next((b for b in reversed(parsed_balances[:start]) if b is not None), None)
            prev_bal_text = f"{prev_non_null:,.2f}" if prev_non_null is not None else ""

        # 列宽计算：前 3 列固定；金额/余额等宽右对齐；摘要与对手户名按比例分配剩余宽
        fixed_x = table.get("fixed_col_x", [32.0, 63.86, 112.71, 165.81])
        right_edge = float(table.get("right_edge", 563.0))
        numeric_width = 58.41
        for r_vals, amt, bal in zip(chunk, chunk_amts, chunk_bals):
            atxt = f"{amt:,.2f}" if amt is not None else ""
            btxt = f"{bal:,.2f}" if bal is not None else ""
            need = max(text_width(atxt, "times", 7.5), text_width(btxt, "times", 7.5)) + 11.0
            numeric_width = max(numeric_width, min(95.0, round(need, 2)))
        rem4_7 = right_edge - fixed_x[-1] - 2 * numeric_width
        # 单条超长摘要/户名按约 20 / 16 个汉字宽度封顶估算，避免个别超长值挤压对手户名列导致大量折行
        w4_need, w7_need = 40.0, 40.0
        for r_vals in chunk:
            s4 = _statement_cell_text(r_vals, columns[3])
            s7 = _statement_cell_text(r_vals, columns[6])
            w4_need = max(w4_need, min(153.75, text_width(s4, "song", 7.5)))
            w7_need = max(w7_need, min(120.0, text_width(s7, "song", 7.5)))
        ratio4 = w4_need / (w4_need + w7_need) if (w4_need + w7_need) else 0.55
        ratio4 = max(0.45, min(0.60, ratio4))
        w4 = round(rem4_7 * ratio4, 2)
        # col_xs 共 8 个列边界，总右边界严格落在 right_edge
        x3 = fixed_x[3]
        x4 = round(x3 + w4, 2)
        x5 = round(x4 + numeric_width, 2)
        x6 = round(x5 + numeric_width, 2)
        col_xs = [fixed_x[0], fixed_x[1], fixed_x[2], x3, x4, x5, x6, right_edge]

        # 末行基线与页脚纵向偏移（页脚随最后一行上移）
        first_row_base = float(table.get("first_row_baseline", 138.75))
        pitch = float(table.get("row_pitch", 19.0))
        last_row_y = first_row_base + max(0, len(chunk) - 1) * pitch
        footer_dy = last_row_y - (first_row_base + (per_page - 1) * pitch)

        pages_out.append({
            "page_no": pidx + 1,
            "total_pages": total_pages,
            "col_xs": col_xs,
            "rows": chunk,
            "last_row_y": last_row_y,
            "footer_dy": footer_dy,
            "prev_bal_text": prev_bal_text,
            "end_bal_text": resolved_header.get("期末余额", ""),
            "period_text": resolved_header.get("账单所属期间", ""),
            "bank_name": resolved_header.get("开户银行", ""),
            "account_no": resolved_header.get("账号", ""),
            "account_name": resolved_header.get("账户名称", ""),
            "print_time": print_time,
            "bank_signature": bank_signature,
        })
    summary = {"rows": total_rows, "pages": total_pages,
               "amount": "", "totals": {}, "pdf_error": "",
               "end_balance": resolved_header.get("期末余额", "")}
    return pages_out, summary


def render_pdf_statement(records, config: dict, bg_path: Path, common: dict, dest: Path) -> tuple[Path, dict]:
    pages_data, summary = build_statement_pages_data(records, config, common)
    pdf_cfg = config["pdf"]
    table = pdf_cfg["table"]
    master_doc = _open_bg(bg_path)
    doc = fitz.open()
    try:
        rect = master_doc[0].rect
        for pdata in pages_data:
            page = doc.new_page(width=rect.width, height=rect.height)
            page.show_pdf_page(page.rect, master_doc, 0)
            _draw_statement_page(page, table, pdata, pdf_cfg)
        doc.subset_fonts()
        dest = Path(dest)
        dest.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(dest), garbage=4, deflate=True)
        summary["pdf_error"] = ""
        return dest, summary
    finally:
        master_doc.close()
        doc.close()


def _draw_statement_page(page, table: dict, pdata: dict, pdf_cfg: dict):
    # 清除底版第一页可能存在的示例占位文字？底版本身是干净骨架（仅固定标题/英文/开户银行等静态标签），
    # 动态部分（列宽框线、列标题、数据行、上页余额、页脚）全部在此按精确坐标绘制。
    col_xs = pdata["col_xs"]
    # 表头框线：顶线、底线、各竖线
    top_y, bottom_y = float(table.get("header_top_y", 105.5)), float(table.get("header_bottom_y", 125.5))
    left_x, right_x = col_xs[0], col_xs[-1]
    for yy in (top_y, bottom_y):
        page.draw_line((left_x, yy), (right_x, yy), color=(0, 0, 0), width=0.5)
    for xx in col_xs:
        page.draw_line((xx, top_y), (xx, bottom_y), color=(0, 0, 0), width=0.5)

    columns = table["columns"]
    for i, col in enumerate(columns):
        cx = (col_xs[i] + col_xs[i + 1]) / 2
        draw_text(page, cx, 115.5, col.get("header", ""), size=7.0, font="song", align="center")
        draw_text(page, cx, 121.5, col.get("sub", ""), size=6.0, font="times_bold", align="center")

    # 表头数值字段
    hc = pdf_cfg.get("header_coords") or {}
    bank_xy = hc.get("bank_name", [77.0, 51.5])
    period_xy = hc.get("period", [563.0, 51.5])
    acct_xy = hc.get("account_no", [57.0, 73.5])
    name_xy = hc.get("account_name", [77.0, 93.5])
    draw_text(page, float(bank_xy[0]), float(bank_xy[1]), pdata["bank_name"], size=10.0, font="song")
    draw_text(page, float(period_xy[0]), float(period_xy[1]), pdata["period_text"], size=10.0, font="times", align="right")
    draw_text(page, float(acct_xy[0]), float(acct_xy[1]), pdata["account_no"], size=10.0, font="times")
    draw_text(page, float(name_xy[0]), float(name_xy[1]), pdata["account_name"], size=10.0, font="song")

    # 上页余额：数值右对齐到 563.0，标签「上页余额:」紧贴数值左边缘（与原稿一致）
    prev_val = pdata["prev_bal_text"]
    prev_w = text_width(prev_val, "times", 10.0)
    draw_text(page, 563.0, 93.5, prev_val, size=10.0, font="times", align="right")
    draw_text(page, 563.0 - prev_w - text_width("上页余额:", "song", 10.0), 93.5,
              "上页余额:", size=10.0, font="song")

    # 明细行
    first_y = float(table.get("first_row_baseline", 138.75))
    pitch = float(table.get("row_pitch", 19.0))
    for r_idx, r_vals in enumerate(pdata["rows"]):
        base_y = first_y + r_idx * pitch
        for c_idx, col in enumerate(columns):
            text = _statement_cell_text(r_vals, col)
            if not text:
                continue
            align = col.get("align", "center")
            if align == "right":
                draw_text(page, col_xs[c_idx + 1] - 5.0, base_y, text,
                          size=7.5, font="times", align="right", max_width=col_xs[c_idx + 1] - col_xs[c_idx] - 7.0)
            elif align == "left":
                draw_text(page, col_xs[c_idx] + 3.0, base_y, text,
                          size=7.5, font="song", align="left", max_width=col_xs[c_idx + 1] - col_xs[c_idx] - 6.0)
            else:
                fkind = _field_font_kind(text, "")
                col_w = col_xs[c_idx + 1] - col_xs[c_idx]
                line1, line2 = _wrap_two_lines(text, col_w - 0.05, fkind, 7.5)
                if line2:
                    draw_text(page, (col_xs[c_idx] + col_xs[c_idx + 1]) / 2, base_y - 3.75, line1,
                              size=7.5, font=fkind, align="center", max_width=col_w - 0.05)
                    draw_text(page, (col_xs[c_idx] + col_xs[c_idx + 1]) / 2, base_y + 3.75, line2,
                              size=7.5, font=fkind, align="center", max_width=col_w - 0.05)
                else:
                    draw_text(page, (col_xs[c_idx] + col_xs[c_idx + 1]) / 2, base_y, line1,
                              size=7.5, font=fkind, align="center", max_width=col_w - 0.05)

    # 页脚（末页随最后一行整体上移）
    dy = pdata["footer_dy"]
    f0 = 716.5 + dy
    page.draw_line((32.0, 705.5 + dy), (563.0, 705.5 + dy), color=(0, 0, 0), width=0.5)
    draw_text(page, 32.0, f0, f"第{pdata['page_no']}页/共{pdata['total_pages']}页", size=10.0, font="song")
    draw_text(page, 160.5, f0, "期末余额:", size=10.0, font="song")
    draw_text(page, 205.5, f0, pdata["end_bal_text"], size=10.0, font="times")
    draw_text(page, 292.0, f0, "打印时间：", size=10.0, font="song")
    draw_text(page, 342.0, f0, pdata["print_time"], size=10.0, font="song")
    draw_text(page, 463.0, f0, pdata["bank_signature"], size=10.0, font="song")

    draw_text(page, 32.0, f0 + 12.0, "特别提示", size=10.0, font="song")
    draw_text(page, 72.0, f0 + 12.0, "Special Notice", size=6.0, font="song")
    notices = [
        (20.0, "song", "    若每月5日前未收到对账单，请务必于当月10日前与开户行联系，多谢合作。"),
        (28.0, "times", "        If you do not receive the Statement of Account by the 5th day of each month, please contact the account opening bank before the 10th day of the month, Thank you for your kind cooperation."),
        (36.0, "song", "    若本行于发出此单后10日内仍未收到您的回复，则一切账项均作实论。"),
        (44.0, "times", "        If no discrepancies are reported from you within 10 day of this statement, it will be deemed to be the final record."),
    ]
    for offset, fkind, txt in notices:
        draw_text(page, 32.0, f0 + offset, txt, size=6.0, font=fkind)


def export_pdf_statement(records, config, bg_path, directory, common, stem=None):
    cfg = config or {}
    clean_stem = stem or cfg.get("name", "账务明细清单")
    destination = unique_file(Path(directory), clean_stem, suffix=".pdf")
    try:
        path, summary = render_pdf_statement(records, config, bg_path, common, destination)
        summary["pdf_error"] = ""
        return path, summary
    except Exception as exc:
        destination.unlink(missing_ok=True)
        raise
