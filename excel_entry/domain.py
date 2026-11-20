from __future__ import annotations

import json
import re
from dataclasses import asdict, dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from uuid import uuid4


@dataclass
class Value:
    text: str = ""
    source: str = ""
    state: str = "ok"  # ok, blank, formula_missing, error, uncertain, precision
    confidence: float | None = None
    bbox: list[float] | None = None


@dataclass
class Record:
    fields: dict[str, Value] = field(default_factory=dict)
    id: str = field(default_factory=lambda: uuid4().hex)
    edits: dict[str, str] = field(default_factory=dict)
    direction: str = ""
    direction_confirmed: bool = False
    skipped: bool = False
    confirmed: set[str] = field(default_factory=set)
    output: str = ""
    error: str = ""
    pdf_output: str = ""
    pdf_error: str = ""

    def text(self, key: str) -> str:
        return self.edits.get(key, self.fields.get(key, Value()).text)

    def edit(self, key: str, text: str):
        self.edits[key] = text
        self.confirmed.discard(key)
        self.output = self.error = self.pdf_output = self.pdf_error = ""


def money(text: str) -> Decimal | None:
    text = str(text).strip().replace(",", "").replace("，", "")
    if not text:
        return None
    text = re.sub(r"^(?:人民币|RMB|CNY|[¥￥])\s*", "", text, flags=re.I)
    try:
        value = Decimal(text)
    except InvalidOperation as exc:
        raise ValueError("金额格式错误") from exc
    if not value.is_finite() or value < 0:
        raise ValueError("金额必须是有限的非负数")
    if value != value.quantize(Decimal("0.01")):
        raise ValueError("金额超过两位小数，需人工核对")
    return value


def uppercase_money(value: Decimal) -> str:
    if not value.is_finite() or value < 0 or value >= Decimal("10000000000000000"):
        raise ValueError("金额大写范围为 0 至小于一京")
    if value != value.quantize(Decimal("0.01")):
        raise ValueError("金额超过两位小数")
    digits = "零壹贰叁肆伍陆柒捌玖"

    def group(n: int) -> str:
        result, pending = "", False
        for divisor, unit in ((1000, "仟"), (100, "佰"), (10, "拾"), (1, "")):
            d, n = divmod(n, divisor)
            if d:
                if pending and result:
                    result += "零"
                result += digits[d] + unit
                pending = False
            elif result:
                pending = True
        return result

    integer = int(value)
    groups = []
    remaining = integer
    while remaining:
        groups.append(remaining % 10000)
        remaining //= 10000
    result, gap = "", False
    for index in range(len(groups) - 1, -1, -1):
        n = groups[index]
        if not n:
            gap = True
            continue
        if result and (gap or n < 1000):
            result += "零"
        result += group(n) + ("", "万", "亿", "万亿")[index]
        gap = False
    result = (result or "零") + "元"
    cents = int((value - integer) * 100)
    jiao, fen = divmod(cents, 10)
    if not cents:
        return result + "整"
    if jiao:
        result += digits[jiao] + "角"
    elif integer and fen:
        result += "零"
    if fen:
        result += digits[fen] + "分"
    return result


def mapped_values(record: Record, mappings: dict[str, str], common: dict[str, str]):
    values = {}
    for target, source in mappings.items():
        if source.startswith("公共:"):
            values[target] = common.get(source[3:], "")
        elif source.startswith("固定:"):
            values[target] = source[3:]
        else:
            values[target] = record.text(source)
    return values


def transform_template_values(values: dict[str, object], fields: dict[str, str]):
    """Apply custom template value transforms without coercing blanks to zero."""
    result = dict(values)
    for target, transform in fields.items():
        value = result.get(target)
        if value in (None, ""):
            result[target] = ""
        elif transform == "金额":
            result[target] = money(value)
        elif transform == "大写":
            amount = money(value)
            result[target] = uppercase_money(amount) if amount is not None else ""
        elif transform == "回单金额":
            # 银行回单把币种、大写和数字写在同一个格里，顺序固定。
            amount = money(value)
            result[target] = ("" if amount is None
                              else f"人民币{uppercase_money(amount)}RMB{amount:,.2f}")
    return result


def direction_and_issues(record: Record, mappings: dict[str, str], common: dict[str, str]):
    values = mapped_values(record, mappings, common)
    issues = []
    incoming = outgoing = None
    for name in ("转入金额", "转出金额"):
        try:
            parsed = money(values.get(name, ""))
            if name == "转入金额":
                incoming = parsed
            else:
                outgoing = parsed
        except ValueError as exc:
            issues.append(f"{name}：{exc}")
    inferred = "汇入" if incoming is not None and incoming > 0 and not outgoing else (
        "汇出" if outgoing is not None and outgoing > 0 and not incoming else "")
    receipt = values.get("回单类型", "")
    declared = "汇入" if any(x in receipt for x in ("汇入", "收入", "转入", "收款")) else (
        "汇出" if any(x in receipt for x in ("汇出", "支出", "转出", "付款")) else "")
    direction = record.direction if record.direction_confirmed else inferred
    if not direction:
        issues.append("请确认收付款方向（金额为空、均为零或同时存在）")
    if inferred and declared and inferred != declared and not record.direction_confirmed:
        issues.append("金额方向与回单类型冲突，请确认方向")
    amount = incoming if direction == "汇入" else outgoing if direction == "汇出" else None
    # Explicit direction may select the other side; never borrow the opposite amount.
    if direction and amount is None:
        try:
            amount = money(values.get("金额", ""))
        except ValueError as exc:
            issues.append(str(exc))
    if amount is None:
        issues.append("缺少当前方向的金额")
    elif amount >= Decimal("1000000000000"):
        issues.append("金额超过当前 Excel 安全精度范围，需另行处理")
    elif amount == 0 and not record.direction_confirmed:
        issues.append("零金额需明确确认方向")
    for target, source in mappings.items():
        value = record.fields.get(source)
        if value and source not in record.edits and source not in record.confirmed:
            if value.state not in ("ok", "blank"):
                issues.append(f"{target}：来源{value.state}（{value.source}），需修改或确认")
            elif value.confidence is not None and value.confidence < .85:
                issues.append(f"{target}：识别置信度低，需修改或确认")
    values["金额"] = amount
    values["金额大写"] = uppercase_money(amount) if amount is not None and amount < Decimal("1000000000000") else ""
    values["方向"] = direction
    for side in ("付款人", "收款人"):
        own = (side == "收款人") == (direction == "汇入")
        prefix = "本方" if own else "对方"
        for target, suffix in (("户名", "户名"), ("账号", "账号"), ("开户行", "开户行"),
                               ("开户行号", "开户行号")):
            values[side + target] = values.get(prefix + suffix, "")
    return direction, values, list(dict.fromkeys(issues))


DEFAULT_FILENAME_PATTERN = "{序号:03d}_{方向}_{记录号}"
FILENAME_FIELDS = ("序号", "方向", "记录号", "对方户名", "金额", "金额大写", "时间戳", "摘要", "模板名")
PLACEHOLDER = re.compile(r"\{([^{}:]+)(?::([^{}]+))?\}")


def build_export_name(pattern, values, direction, record, index, config):
    """按用户自定义规则生成导出文件名（不含扩展名）。

    变量取自校验后的 values，所以金额、日期、对方户名与写入表格的内容完全一致。
    """
    values = values or {}
    config = config or {}

    def resolve(name, fmt):
        name = name.strip()
        if name == "序号":
            value = index
        elif name == "方向":
            value = direction
        elif name == "记录号":
            value = record.id[:8]
        elif name == "模板名":
            value = config.get("name", "")
        elif name == "对方户名":
            key = "付款人户名" if direction == "汇入" else "收款人户名"
            value = values.get(key, "")
        elif name == "金额":
            value = values.get("金额", "")
        elif name == "金额大写":
            value = values.get("金额大写", "")
        elif name == "时间戳":
            value = values.get("时间戳") or values.get("交易时间") or values.get("会计日期") or ""
        elif name == "摘要":
            value = values.get("摘要") or values.get("用途") or ""
        else:
            value = values.get(name, "")
        if value is None:
            value = ""
        if fmt:
            try:
                return format(value, fmt)
            except Exception:
                return str(value)
        return str(value)

    text = PLACEHOLDER.sub(lambda match: resolve(match.group(1), match.group(2)), pattern or "")
    # 空格保留（文件名允许），连续下划线合并；非法字符交给 unique_file 统一替换
    text = re.sub(r"_{2,}", "_", text).strip("_ .")
    return text or f"{index:03d}_{direction}_{record.id[:8]}"


def unique_file(directory: Path, stem: str, suffix: str = ".xlsx") -> Path:
    directory.mkdir(parents=True, exist_ok=True)
    stem = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", stem).strip(" .")[:100] or "输出"
    if stem.upper() in {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}:
        stem = "_" + stem
    index = 1
    while True:
        candidate = directory / (stem + (f"_{index}" if index > 1 else "") + suffix)
        # Reserve the name exclusively so concurrent export never overwrites a file.
        try:
            with candidate.open("xb"):
                pass
            return candidate
        except FileExistsError:
            index += 1


def save_json(path: Path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(path.suffix + ".tmp")
    temporary.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    temporary.replace(path)


def record_dict(record: Record):
    data = asdict(record)
    data["confirmed"] = sorted(record.confirmed)
    return data


def record_from_dict(data):
    data = dict(data)
    data["fields"] = {key: Value(**value) for key, value in data["fields"].items()}
    data["confirmed"] = set(data.get("confirmed", []))
    return Record(**data)
