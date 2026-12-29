"""统一导出命名与目录规则（明细批量导出 / PDF 盖章加图 / 回单导出共用）。

规则：
- 批次文件夹：{单位简称}_{险种全称}_{起始YYYYMM}-{结束YYYYMM}_{类型}，如「焦点_生育保险_202605-202611_明细表」；
- 明细/叠图单文件：{险种简称}_{月份YYYYMM}.扩展名，如「生育_202605.pdf」；
- ZIP 与批次文件夹同名（放在批次文件夹旁边，内部含一层同名文件夹），不再出现「叠图.zip」；
- 不常驻时间戳、不写导出说明 CSV；目标文件夹（或同名 ZIP）已存在时才在名称后追加时间避让；
- 清理 Windows 非法字符 \\ / : * ? " < > | 及控制字符，处理尾部空格/点；
- 不触碰任何已导出的历史文件或文件夹。
"""

from __future__ import annotations

import re
import zipfile
from datetime import datetime
from pathlib import Path

# (险种全称, 险种简称)：与四个明细模板「养老/工伤/医保/生育 缴费明细」一一对应
INSURANCE_PAIRS: dict[str, tuple[str, str]] = {
    "养老": ("养老保险", "养老"),
    "工伤": ("工伤保险", "工伤"),
    "医保": ("医疗保险", "医保"),
    "生育": ("生育保险", "生育"),
}
# 固定展示/分组顺序：养老、工伤、医保、生育
INSURANCE_ORDER = ("养老", "工伤", "医保", "生育")

INVALID_CHARS = re.compile(r'[\\/:*?"<>|\x00-\x1f]')
_RESERVED_NAMES = {"CON", "PRN", "AUX", "NUL",
                   *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}

# 文件名里紧跟在年月前的常见非单位词，避免把「生育保险202605」的「生育保险」误当单位简称
_NON_UNIT_PREFIX_WORDS = ("保险", "缴费", "明细", "生育", "医疗", "医保", "养老", "工伤",
                          "汇总", "清单", "社保", "报表", "台账")

_COMPANY_SUFFIX = re.compile(r"(有限责任公司|股份有限公司|有限公司|集团公司|分公司|公司)$")
_REGION_PREFIX = re.compile(r"^[\u4e00-\u9fa5]{2,7}?(?:省|市|自治区|区|县|旗)")
_INDUSTRY_SUFFIXES = (
    "卫生用品", "生活用品", "卫生材料", "医用材料", "无纺布", "纸业", "科技", "实业",
    "工贸", "商贸", "贸易", "电子商务", "电子科技", "电子", "鞋业", "服饰", "服装",
    "纺织", "针织", "塑胶", "塑料", "五金", "机械", "建材", "食品", "日用品", "护理用品",
)


def sanitize_component(text, fallback: str = "") -> str:
    """清理 Windows 非法文件名字符、控制字符与首尾空格/点；保留中文字符与下划线结构。"""
    cleaned = INVALID_CHARS.sub("_", str(text or ""))
    cleaned = cleaned.strip(" .\t\r\n")
    # 避免连续下划线过长，保持可读
    cleaned = re.sub(r"_{3,}", "__", cleaned)
    if cleaned.upper() in _RESERVED_NAMES:
        cleaned = "_" + cleaned
    return cleaned or fallback


def insurance_pair(text: str | None) -> tuple[str, str] | None:
    """从模板名、文件名或险种文字识别险种，返回 (险种全称, 险种简称)，如 ('生育保险', '生育')。"""
    value = str(text or "")
    if not value:
        return None
    if "养老" in value:
        return INSURANCE_PAIRS["养老"]
    if "工伤" in value:
        return INSURANCE_PAIRS["工伤"]
    # 「生育」优先于「医疗/医保」：生育相关文件名通常同时带「生育」与「缴费明细」
    if "生育" in value:
        return INSURANCE_PAIRS["生育"]
    if "医保" in value or "医疗" in value:
        return INSURANCE_PAIRS["医保"]
    return None


def normalize_yyyymm(value: str) -> str:
    """把 202605 / 2026-05 / 2026年5月 等规整为 YYYYMM；无效返回空串。"""
    match = re.search(r"(20\d{2})\D{0,3}(0?[1-9]|1[0-2])\D?", str(value or ""))
    if not match:
        return ""
    year, month = int(match.group(1)), int(match.group(2))
    if not (1 <= month <= 12) or not (2000 <= year <= 2099):
        return ""
    return f"{year}{month:02d}"


def extract_month(text: str) -> str:
    """从文件名/标题文字提取费款所属月份（YYYYMM），优先「费款所属期/缴费期间」同行文字。"""
    value = str(text or "")
    if not value:
        return ""
    # 1. 明确的所属期/缴费期间标签优先（避免拿到打印日期、经办日期）
    label_pattern = re.compile(r"(?:费款所属期|缴费期间|所属期)\s*[：:]?\s*([^\n]{0,30})")
    for match in label_pattern.finditer(value):
        month = _month_in_fragment(match.group(1))
        if month:
            return month
    # 2. 按行查找年月（跳过打印日期/经办日期行）
    for line in value.splitlines():
        if any(label in line for label in ("打印日期", "经办日期", "缴款日期", "交易日期")):
            continue
        month = _month_in_fragment(line)
        if month:
            return month
    return _month_in_fragment(value)


def _month_in_fragment(fragment: str) -> str:
    # 中文写法：2026年05月 / 2026 年 6 月
    cn = re.search(r"(20\d{2})\s*年\s*(0?[1-9]|1[0-2])\s*月", fragment)
    if cn:
        return f"{int(cn.group(1))}{int(cn.group(2)):02d}"
    # 分隔写法：2026-05 / 2026.05 / 2026_05（_ 连接时排除紧跟险种名的误配，需前后非数字）
    sep = re.search(r"(?<!\d)(20\d{2})[-./](0[1-9]|1[0-2])(?!\d)", fragment)
    if sep:
        return f"{sep.group(1)}{sep.group(2)}"
    # 紧凑六位：202605（前后不能是数字，避免截断身份证号/金额）
    compact = re.search(r"(?<!\d)(20\d{2})(0[1-9]|1[0-2])(?!\d)", fragment)
    if compact:
        return f"{compact.group(1)}{compact.group(2)}"
    return ""


def short_unit_name(full_name: str = "", source_filename: str = "") -> str:
    """提取单位简称：优先源文件名前缀（如「焦点202605…」→焦点、「悦健2026年…」→悦健），
    否则从单位全称剥离行政区划、公司后缀与常见行业后缀推导；提取不到返回空串由用户填写。"""
    stem = Path(str(source_filename or "")).stem
    if stem:
        prefix_match = re.match(r"^[\s_\-（(]*([\u4e00-\u9fa5]{2,12}?)(?=\s*_?\s*20\d{2})", stem)
        if prefix_match:
            candidate = sanitize_component(prefix_match.group(1))
            if len(candidate) >= 2 and not any(word in candidate for word in _NON_UNIT_PREFIX_WORDS):
                return candidate

    name = re.sub(r"\s+", "", str(full_name or ""))
    name = re.sub(r"[（(][^）)]*[）)]", "", name)
    if not name:
        return ""
    # 去掉末尾公司类型后缀
    core = _COMPANY_SUFFIX.sub("", name)
    # 去掉前导省/市/区/县（最多两段，如「福建省泉州市…」→ 剩余主体）
    for _ in range(2):
        stripped = _REGION_PREFIX.sub("", core)
        if stripped == core:
            break
        if len(_COMPANY_SUFFIX.sub("", stripped)) >= 2:
            core = stripped
    # 逐级剥离常见行业后缀（剥离后仍需至少 2 个字，避免把字号本身误删）
    for _ in range(2):
        for suffix in _INDUSTRY_SUFFIXES:
            if core.endswith(suffix) and len(core) - len(suffix) >= 2:
                core = core[:-len(suffix)]
                break
        else:
            break
    core = sanitize_component(core)
    return core if len(core) >= 2 else ""


def batch_folder_name(unit_short: str, insurance_full: str, start_month: str,
                      end_month: str, kind_label: str) -> str:
    """生成 {单位简称}_{险种}_{起YYYYMM}-{止YYYYMM}_{类型} 文件夹名。"""
    unit = sanitize_component(unit_short, "单位")
    ins = sanitize_component(insurance_full, "险种")
    start = sanitize_component(start_month, "起始") if not re.fullmatch(r"\d{6}", str(start_month or "")) else start_month
    end = sanitize_component(end_month, "结束") if not re.fullmatch(r"\d{6}", str(end_month or "")) else end_month
    kind = sanitize_component(kind_label, "明细表")
    return sanitize_component(f"{unit}_{ins}_{start}-{end}_{kind}")


def monthly_file_stem(insurance_short: str, month_yyyymm: str) -> str:
    """{险种简称}_{YYYYMM} 文件基名（不含扩展名）。"""
    return sanitize_component(f"{sanitize_component(insurance_short, '明细')}_{month_yyyymm}")


def unique_stems(stems: list[str]) -> list[str]:
    """按传入顺序去重：同名时第 2 个起追加 _2、_3（用于同月重复文件的防御性兜底）。"""
    counts: dict[str, int] = {}
    result: list[str] = []
    used: set[str] = set()
    for stem in stems:
        base = sanitize_component(stem, "文件")
        key = base.casefold()
        count = counts.get(key, 0) + 1
        counts[key] = count
        candidate = base if count == 1 else f"{base}_{count}"
        while candidate.casefold() in used:
            count += 1
            candidate = f"{base}_{count}"
        used.add(candidate.casefold())
        result.append(candidate)
    return result


def allocate_batch_dir(parent: Path, base_name: str, with_zip: bool = True) -> Path:
    """返回一个不覆盖现有文件的批次文件夹路径（不创建目录）。

    仅当目标文件夹（或目标 ZIP）已存在时，才在名称后追加时间戳 `_YYYYMMDDHHMMSS` 避让；
    同一秒内仍冲突再追加 `_2`、`_3`。
    """
    parent = Path(parent)
    base_name = sanitize_component(base_name, "导出批次")
    candidate = base_name
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    extra = 0
    while True:
        folder = parent / candidate
        zip_path = parent / f"{candidate}.zip"
        conflict = folder.exists() or (with_zip and zip_path.exists())
        if not conflict:
            return folder
        extra += 1
        suffix = stamp if extra == 1 else f"{stamp}_{extra - 1}"
        candidate = f"{base_name}_{suffix}"


def create_zip_archive(batch_dir: Path) -> Path:
    """为批次文件夹生成同名 ZIP（与文件夹同级，内部含一层同名文件夹，按文件名排序写入）。"""
    batch_dir = Path(batch_dir)
    zip_path = batch_dir.parent / f"{batch_dir.name}.zip"
    tmp_zip = batch_dir.parent / f".{batch_dir.name}.zip.tmp"
    files = sorted((p for p in batch_dir.rglob("*") if p.is_file()),
                   key=lambda p: p.relative_to(batch_dir).as_posix())
    try:
        with zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            for file_path in files:
                arcname = f"{batch_dir.name}/{file_path.relative_to(batch_dir).as_posix()}"
                archive.write(file_path, arcname)
        if zip_path.exists():
            zip_path.unlink()
        tmp_zip.replace(zip_path)
    finally:
        tmp_zip.unlink(missing_ok=True)
    return zip_path


def group_key_for_insurance(pair: tuple[str, str] | None, fallback_label: str = "") -> tuple[str, str, str]:
    """分组键 (简称, 全称, 排序短键)。未识别出四险时回退为模板名/标签，排序排在四险之后。"""
    if pair:
        full, short = pair
        return short, full, short
    label = sanitize_component(fallback_label, "其他")
    return label, label, f"zz_{label}"


def _group_sort_key(short: str, full: str) -> tuple[int, str]:
    if short in INSURANCE_ORDER:
        return INSURANCE_ORDER.index(short), ""
    return len(INSURANCE_ORDER), full or short


def group_insights_by_insurance(insights: list[dict]) -> list[dict]:
    """把 inspect_pdf_for_naming 的结果按险种分组（险种固定顺序），组内按月份升序（无月份排后按原名）。"""
    groups: dict[tuple[str, str], dict] = {}
    for item in insights:
        short, full = item.get("short", ""), item.get("full", "")
        key = (short or full or "其他", full or short or "其他")
        entry = groups.setdefault(key, {"short": key[0], "full": key[1], "items": []})
        entry["items"].append(item)
    result = sorted(groups.values(), key=lambda g: _group_sort_key(g["short"], g["full"]))
    for entry in result:
        entry["items"].sort(key=lambda x: (x.get("month") or "999999", x["path"].name))
        months = sorted({x["month"] for x in entry["items"] if x.get("month")})
        entry["months"] = months
        entry["start"] = months[0] if months else ""
        entry["end"] = months[-1] if months else ""
    return result


def inspect_pdf_for_naming(pdf_path, fallback_ins_pair=None) -> dict:
    """解析叠图来源 PDF 的命名要素：险种（全称/简称）、YYYYMM 月份、单位全称与推导的单位简称。

    优先读文件名；文件名缺少月份/险种时再读 PDF 首页文本（只读，不改文件）。
    """
    path = Path(pdf_path)
    pair = insurance_pair(path.stem) or fallback_ins_pair
    month = extract_month(path.stem)
    unit_name = ""
    # 文件名形如「生育_202605」通常不含单位名，因此轻量读一次首页文本兜底险种/月份并取单位名称（失败忽略）
    try:
        import pymupdf
        with pymupdf.open(path) as doc:
            text = doc[0].get_text("text") if doc.page_count else ""
    except Exception:
        text = ""
    if text:
        if pair is None:
            title_match = re.search(r"([^\n]{0,20}(?:养老|工伤|医疗|医保|生育)[^\n]{0,14}(?:缴费)?明细表)", text)
            pair = (insurance_pair(title_match.group(1)) if title_match else None) or pair
        if not month:
            month = extract_month(text)
        unit_match = re.search(r"单位名称\s*[：:]\s*([^\n]+)", text)
        if unit_match:
            raw_unit = re.split(r"\s{2,}|单位编号|单位代码|社保编码|统一社会信用", unit_match.group(1))[0]
            unit_name = raw_unit.strip(" ：:，,")
    short = pair[1] if pair else ""
    full = pair[0] if pair else ""
    return {
        "path": path,
        "short": short,
        "full": full,
        "month": month,
        "unit_name": unit_name,
        "unit_short": short_unit_name(unit_name, path.name),
    }
