"""本机模板库备份：把当前生效的全部模板（JSON 配置 + 映射 + 分流规则 + PDF 底图 / Excel 底版）
同步到一个独立、干净的本地目录，方便用户定期把整个文件夹打包上传到云盘。

目录结构（每个模板自包含在一个子目录里，相对资源路径始终有效）：
    <备份根目录>/
      .票单助手模板库            标记文件（只有存在该标记才会自动清理旧的「模板库」目录）
      manifest.json             备份时间、模板总数、按公司统计、每个模板清单与哈希
      备份说明.txt               结构与上传云 / 恢复导入说明
      模板库/
        <公司分组>/<模板名>/<原JSON文件名> + pdf_bg/*.pdf（或 *.xlsx 底版）
"""
from __future__ import annotations

from datetime import datetime
import hashlib
import json
import os
from pathlib import Path
import shutil

from .runtime import load_settings, save_settings

MARKER_NAME = ".票单助手模板库"
ENV_BACKUP_DIR = "EXCEL_ENTRY_TEMPLATE_BACKUP_DIR"


def default_backup_root() -> Path:
    """备份目录优先级：环境变量 > 用户设置 template_backup_dir > D:\\票单助手模板备份 > 文档目录。"""
    env_val = os.environ.get(ENV_BACKUP_DIR, "").strip()
    if env_val:
        return Path(env_val)
    saved = str(load_settings().get("template_backup_dir") or "").strip()
    if saved:
        return Path(saved)
    if Path("D:/").exists():
        return Path("D:/票单助手模板备份")
    docs = Path.home() / "Documents"
    base = docs if docs.is_dir() else Path.home()
    return base / "票单助手模板备份"


def set_backup_root(path: str | Path, *, persist: bool = True) -> Path:
    target = Path(path).resolve()
    if persist and not os.environ.get(ENV_BACKUP_DIR):
        settings = load_settings()
        settings["template_backup_dir"] = str(target)
        save_settings(settings)
    return target


def _safe_name(text: str, fallback: str = "未命名") -> str:
    raw = str(text or "").strip()
    cleaned = "".join(ch if ch not in '<>:"/\\|?*\r\n\t' else "_" for ch in raw).rstrip(" .")
    return cleaned[:60] or fallback


def _safe_rel_asset(rel: str, fallback_subdir: str = "") -> str:
    """把资源相对路径规整为备份子目录内的安全相对路径（去掉盘符、.. 等）。"""
    norm = str(rel or "").replace("\\", "/").strip()
    parts = [p for p in norm.split("/") if p not in ("", ".", "..") and ":" not in p]
    if not parts:
        return ""
    if fallback_subdir and parts[0] != fallback_subdir:
        return f"{fallback_subdir}/{parts[-1]}"
    return "/".join(parts)


def _group_of(config: dict) -> str:
    explicit = str(config.get("company") or "").strip()
    if explicit:
        return explicit
    name = str(config.get("name") or "")
    if "招商银行" in name or name.startswith("招行"):
        return "招商银行"
    kind = config.get("kind")
    if kind == "detail" or any(k in name for k in ("养老", "工伤", "医保", "医疗", "生育")):
        return "社保缴费"
    if kind == "receipt":
        return "通用银行回单"
    return "其他模板"


def backup_templates(items, backup_root: str | Path | None = None) -> dict:
    """把 [(config, json_path)] 同步写入本机备份目录，返回备份摘要字典。"""
    root = Path(backup_root).resolve() if backup_root else default_backup_root()
    root.mkdir(parents=True, exist_ok=True)
    marker = root / MARKER_NAME
    had_marker = marker.exists()
    if (root / "模板库").exists() and not had_marker:
        raise RuntimeError(
            f"目录 {root} 下已存在非本软件创建的「模板库」文件夹，为避免覆盖请另选专用备份目录。")
    marker.write_text("票单助手本机模板备份目录标记；请勿手动删除，删除后程序将不会自动清理旧文件。\n",
                      encoding="utf-8")

    staging = root / f".staging_{os.getpid()}"
    if staging.exists():
        shutil.rmtree(staging)
    staging.mkdir(parents=True)

    entries = []
    company_counts: dict[str, int] = {}
    # 同一 (company, name) 去重（保留传入顺序中的最后一个，即当前界面生效项）
    deduped: dict[tuple[str, str], tuple[dict, Path]] = {}
    for cfg, json_path in items:
        if not isinstance(cfg, dict) or not cfg.get("name"):
            continue
        jp = Path(json_path) if json_path else Path("")
        # 防御：若传入的是底图/工作簿路径而非 JSON 路径，向上回溯找到对应的模板 JSON
        if jp and jp.suffix.lower() != ".json":
            for cand_dir in (jp.parent, jp.parent.parent):
                matches = sorted(cand_dir.glob("*.json")) if cand_dir.is_dir() else []
                non_manifest = [m for m in matches if m.stem not in ("manifest", "config")]
                if non_manifest:
                    jp = non_manifest[0]
                    break
            else:
                jp = Path(cfg.get("name", "template.json")).with_suffix(".json")
        company = _group_of(cfg)
        deduped[(company, cfg["name"])] = (cfg, jp)

    for (company, name), (cfg, json_path) in deduped.items():
        company_dir_name = _safe_name(company)
        folder_name = _safe_name(name)
        target_folder = staging / "模板库" / company_dir_name / folder_name
        target_folder.mkdir(parents=True, exist_ok=True)

        export_cfg = dict(cfg)
        src_dir = json_path.parent if str(json_path) else Path("")
        # 底版 PDF：统一放到该模板目录的 pdf_bg/ 下并改写备份 JSON 里的相对路径
        bg_rel = (cfg.get("pdf") or {}).get("background")
        if bg_rel:
            src_bg = (src_dir / bg_rel).resolve() if str(src_dir) else Path(bg_rel)
            if src_bg.is_file():
                rel_bg = f"pdf_bg/{src_bg.name}"
                dst_bg = target_folder / rel_bg
                dst_bg.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(src_bg, dst_bg)
                pdf_copy = dict(export_cfg["pdf"])
                pdf_copy["background"] = rel_bg
                export_cfg["pdf"] = pdf_copy

        # Excel 底版：放到模板目录根部（与原 JSON 同级），保证 workbook 相对路径有效
        book_rel = cfg.get("workbook")
        if book_rel and str(book_rel).strip():
            src_book = (src_dir / book_rel).resolve() if str(src_dir) else Path(book_rel)
            if src_book.is_file():
                rel_book = _safe_rel_asset(str(book_rel), "") or src_book.name
                if rel_book.startswith("pdf_bg/"):
                    rel_book = src_book.name
                dst_book = target_folder / rel_book
                dst_book.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(src_book, dst_book)
                export_cfg["workbook"] = rel_book

        json_name = json_path.name if json_path and json_path.suffix.lower() == ".json" else f"{name}.json"
        json_name = _safe_name(Path(json_name).stem) + ".json"
        out_json = target_folder / json_name
        payload = (json.dumps(export_cfg, ensure_ascii=False, indent=2) + "\n").encode("utf-8")
        out_json.write_bytes(payload)
        digest = hashlib.sha256(payload).hexdigest()

        company_counts[company] = company_counts.get(company, 0) + 1
        entries.append({
            "name": name,
            "company": company,
            "kind": cfg.get("kind", ""),
            "engine": cfg.get("engine", "excel"),
            "json": out_json.relative_to(staging).as_posix(),
            "sha256": digest,
            "source_json": str(json_path) if str(json_path) else "",
        })

    now = datetime.now()
    manifest = {
        "app": "票单助手",
        "schema_version": 1,
        "backed_up_at": now.strftime("%Y-%m-%d %H:%M:%S"),
        "template_count": len(entries),
        "company_counts": dict(sorted(company_counts.items())),
        "templates": sorted(entries, key=lambda e: (e["company"], e["name"])),
    }

    live_dir = root / "模板库"
    try:
        if live_dir.exists():
            shutil.rmtree(live_dir)
        shutil.move(str(staging / "模板库"), str(live_dir))
    finally:
        shutil.rmtree(staging, ignore_errors=True)

    manifest_path = root / "manifest.json"
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    readme = (
        "票单助手 — 本机模板库备份说明\n"
        "================================\n"
        f"最近备份时间：{manifest['backed_up_at']}\n"
        f"模板总数：{manifest['template_count']} 个\n\n"
        "一、目录结构\n"
        "  模板库/<公司分组>/<模板名>/   每个模板一个独立文件夹，内含：\n"
        "    *.json                    模板配置（含字段对应 mappings、坐标、分流规则 routing、列名别名 field_aliases）\n"
        "    pdf_bg/*.pdf 或 *.xlsx     该模板所需的底图或 Excel 底版（与 JSON 配套，必须放在一起）\n"
        "  manifest.json               本次备份清单与每个 JSON 的 SHA-256 校验值\n\n"
        "二、定期上传到云\n"
        "  直接右键压缩整个文件夹为 ZIP 上传云盘；或上传「模板库」目录和 manifest.json。\n"
        "  本目录会在软件启动、字段对应保存、导入新模板后自动同步为最新版本。\n\n"
        "三、恢复到软件\n"
        "  单个模板：在软件「模板设置 → 加载模板配置…」选择对应模板子文件夹里的 JSON 即可（底图/底版会自动一起读取）。\n"
        "  也可把「模板库/<公司分组>」下的模板子文件夹复制到软件的用户模板目录后重启。\n"
        "  注意：本目录只是备份副本，软件日常读写的是用户目录下的工作副本；在本目录直接改文件不会立即生效，\n"
        "  需要重新加载导入才会生效。\n"
    )
    (root / "备份说明.txt").write_text(readme, encoding="utf-8")

    return {
        "backup_dir": str(root),
        "count": len(entries),
        "company_counts": manifest["company_counts"],
        "manifest": str(manifest_path),
        "at": manifest["backed_up_at"],
    }
