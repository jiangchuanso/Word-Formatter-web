# -*- coding: utf-8 -*-
"""Command line entry point for Word Formatter Pro."""

from __future__ import annotations

import argparse
import json
import os
import sys
from dataclasses import dataclass
from pathlib import Path

from wfp_config import DEFAULT_CONFIG, FONT_SIZE_MAP, PRESET_GROUPS, apply_preset
from wfp_core import (
    BLANK_LINE_MODE_OPTIONS,
    LEGACY_FORMAT_KEYS,
    LegacyConversionUnavailable,
    normalize_format_options,
    output_extension_for,
    SUPPORTED_FILE_EXTENSIONS,
    WordProcessor,
    WPSAppManager,
    _initialize_com_for_thread,
    _uninitialize_com_for_thread,
)
from wfp_version import __version__


CONFIG_FILE_NAME = "wfp_config.json"
SUPPORTED_EXTENSIONS = set(SUPPORTED_FILE_EXTENSIONS)
FONT_SIZE_NAMES = {value: label.split(" ", 1)[0] for label, value in FONT_SIZE_MAP.items()}
INSTALL_HELP_TEXT = """LibreOffice 安装命令参考：
macOS (Homebrew):
  brew install --cask libreoffice

Debian/Ubuntu:
  sudo apt-get update
  sudo apt-get install libreoffice

Kylin/银河麒麟（apt 系发行版）:
  sudo apt-get update
  sudo apt-get install libreoffice libreoffice-writer

Fedora:
  sudo dnf install libreoffice

Arch Linux:
  sudo pacman -S libreoffice-fresh

安装后请确认 soffice 可用：
  soffice --version

说明：CLI 会在 macOS/Kylin/Linux 处理 .doc/.wps 时自动尝试调用 soffice 转换为 .docx。
如自动查找失败，可在 format 命令中使用 --soffice 指定 soffice 可执行文件路径。
如果 macOS/Kylin/Linux 未安装 LibreOffice，.doc/.wps 会被记录为跳过；.docx/.txt/.md 仍可正常处理。
"""

CONFIG_DESCRIPTIONS = {
    "convert_auto_numbering": ("识别自动编号并转换为文字", "true/false，非 Windows 默认开启；Windows 忽略此项"),
    "page_number_align": ("页码对齐", "奇偶分页 / 居中"),
    "footer_distance": ("页脚距离", "厘米"),
    "line_spacing": ("正文行距", "磅；line_spacing_unit=pt 时使用"),
    "line_spacing_unit": ("正文行距单位", "pt / multiple；默认 pt"),
    "line_spacing_multiple": ("正文行距倍数", "line_spacing_unit=multiple 时使用，默认 1.0"),
    "margin_top": ("上边距", "厘米"),
    "margin_bottom": ("下边距", "厘米"),
    "margin_left": ("左边距", "厘米"),
    "margin_right": ("右边距", "厘米"),
    "title_font": ("题目字体", "例如 方正小标宋简体"),
    "h1_font": ("一级标题字体", "一、二、三、"),
    "h2_font": ("二级标题字体", "（一）（二）"),
    "h3_font": ("三级标题字体", "字体名称或 inherit（默认跟随正文）"),
    "h3_size": ("三级标题字号", "磅值或 inherit（默认跟随正文）"),
    "h3_bold": ("三级标题加粗", "preserve / bold / normal，仅标题部分"),
    "enumeration_bold_mode": ("一是、二是等分项加粗", "off 不处理（默认） / marker 仅序词 / lead 短引领句"),
    "body_font": ("正文字体", "正文和四级标题，供三级标题继承"),
    "page_number_font": ("页码字体", "页脚页码字体"),
    "table_caption_font": ("表格标题字体", "表 1 等标题"),
    "figure_caption_font": ("图形标题字体", "图 1 等标题"),
    "attachment_font": ("附件标识字体", "附件：等段落"),
    "subtitle_font": ("副标题字体", "题目下方副标题"),
    "title_size": ("题目字号", "pt"),
    "h1_size": ("一级标题字号", "pt"),
    "h2_size": ("二级标题字号", "pt"),
    "body_size": ("正文字号", "pt"),
    "page_number_size": ("页码字号", "pt"),
    "table_caption_size": ("表格标题字号", "pt"),
    "figure_caption_size": ("图形标题字号", "pt"),
    "attachment_size": ("附件标识字号", "pt"),
    "subtitle_size": ("副标题字号", "pt"),
    "title_line_spacing": ("题目行距", "磅；title_line_spacing_unit=pt 时使用"),
    "title_line_spacing_unit": ("题目行距单位", "pt / multiple；默认 pt"),
    "title_line_spacing_multiple": ("题目行距倍数", "title_line_spacing_unit=multiple 时使用，默认 1.0"),
    "subtitle_line_spacing": ("副标题行距", "磅；subtitle_line_spacing_unit=pt 时使用"),
    "subtitle_line_spacing_unit": ("副标题行距单位", "pt / multiple；默认 pt"),
    "subtitle_line_spacing_multiple": ("副标题行距倍数", "subtitle_line_spacing_unit=multiple 时使用，默认 1.0"),
    "enable_title_after_blank_line": ("标题后空一行", "true/false，默认 false；已有空行不重复添加，与段落间距互斥"),
    "enable_title_after_spacing": ("设置标题后段落间距", "true/false，默认 false；只作用于主文标题组末尾"),
    "title_after_spacing": ("标题后间距", "非负数；不插入或删除空段落"),
    "title_after_spacing_unit": ("标题后间距单位", "pt / lines，磅 / 行"),
    "enable_attachment_title_after_blank_line": ("附件标题后空一行", "true/false，默认 false；仅附件正文，已有空行不重复添加"),
    "enable_attachment_title_after_spacing": ("设置附件标题后段落间距", "true/false，默认 false；附件清单不应用"),
    "attachment_title_after_spacing": ("附件标题后间距", "非负数；只作用于附件标题组末尾"),
    "attachment_title_after_spacing_unit": ("附件标题后间距单位", "pt / lines，磅 / 行"),
    "enable_signature_formatting": ("启用落款格式化", "true/false，默认 false；仅确认的单一机关署名与日期"),
    "signature_layout": ("落款排法", "sealed / unsealed；盖章公文文字布局 / 不盖章布局，不添加或移动印章"),
    "signature_include_attachments": ("同时处理附件正文落款", "true/false，默认 false；仅已确认附件正文"),
    "signature_normalize_date": ("规范落款日期文字", "true/false，默认 false；有效日期转完整阿拉伯数字年月日，月日不补零"),
    "signature_before_spacing_mode": ("落款段前间距模式", "auto / preserve / custom；按模式 / 保持原间距 / 自定义"),
    "signature_before_spacing": ("落款自定义段前间距", "非负数，custom 时生效；不增删空段落"),
    "signature_before_spacing_unit": ("落款段前间距单位", "pt / lines；Word 段落行单位"),
    "left_indent_cm": ("段落左缩进", "厘米；paragraph_indent_unit=cm 时使用"),
    "right_indent_cm": ("段落右缩进", "厘米；paragraph_indent_unit=cm 时使用"),
    "paragraph_indent_unit": ("段落缩进单位", "cm / chars；默认 cm"),
    "left_indent_chars": ("段落左缩进", "字符；paragraph_indent_unit=chars 时使用"),
    "right_indent_chars": ("段落右缩进", "字符；paragraph_indent_unit=chars 时使用"),
    "first_line_indent_chars": ("首行缩进", "字符，默认 2，0 表示不缩进"),
    "first_line_indent_mode": ("缩进策略", "smart 智能缩进（默认） / preserve 保留原有顶格 / all 全部首行缩进（含抬头）"),
    "title_bold": ("题目加粗", "preserve / bold / normal；旧 true/false 对应 bold/preserve"),
    "subtitle_bold": ("副标题加粗", "preserve / bold / normal"),
    "h1_bold": ("一级标题加粗", "preserve / bold / normal；旧 true/false 对应 bold/preserve"),
    "h2_bold": ("二级标题加粗", "preserve / bold / normal；只作用于标题部分"),
    "attachment_bold": ("附件标识加粗", "preserve / bold / normal"),
    "set_outline": ("设置大纲级别", "true/false"),
    "enable_attachment_formatting": ("附件格式化", "true/false"),
    "force_a4": ("强制 A4", "true/false"),
    "use_custom_english_font": ("单独设置数字和字母字体", "true/false"),
    "english_font": ("数字和字母字体", "默认 Times New Roman"),
    "blank_line_mode": ("TXT/MD 空行模式", "三选一：不改动、删除单空行、保留单空行"),
    "convert_floating_objects": ("浮动对象转插入式", "true/false，浮动图片、嵌入对象和表格改为随文字排布"),
    "media_single_line_spacing": ("图片行单倍行距", "true/false，含图片/嵌入对象的段落改为单倍行距"),
    "normalize_heading_levels": ("标题等级合并优化", "true/false，同格式标题归并等级并补齐跳级，需开启 set_outline"),
    "detect_chapter_section": ("章/节层级识别", "true/false，第X章=1级、第X节=2级，其后编号标题整体顺延"),
    "keep_source_extension": ("保持源文件后缀", "true/false，txt/md 直接输出同名同后缀文本，应用全部非格式化清洗，Word 专属排版跳过"),
    "merge_repeated_table_headers": ("相同表头连续表格合并", "true/false，合并相邻且表头相同的表格并去除重复表头"),
    "remove_cjk_spaces": ("多余空格清理", "true/false，去除中文与中文/英文/数字之间的空格，保留英文之间与数字之间的空格"),
    "enable_table_formatting": ("表格内容自动调整", "true/false"),
    "clear_unused_styles": ("清除未使用自定义样式", "true/false，删除文档中未被引用的自定义（非内置）样式，默认开启"),
    "remove_headers_footers": ("删除页眉页脚", "true/false，删除各节的页眉页脚内容（排版清洗默认开启）"),
    "table_header_font": ("表头字体", "enable_table_formatting 为 true 时生效"),
    "table_font": ("表格正文字体", "enable_table_formatting 为 true 时生效"),
    "table_size": ("表格字号", "pt"),
    "table_line_spacing": ("表格行距", "磅；table_line_spacing_unit=pt 时使用"),
    "table_line_spacing_unit": ("表格行距单位", "pt / multiple；默认 pt"),
    "table_line_spacing_multiple": ("表格行距倍数", "table_line_spacing_unit=multiple 时使用，默认 1.0"),
    "table_row_height_cm": ("表格行高", "厘米"),
    "table_auto_col_width": ("自动调整列宽", "true/false"),
    "table_width_percent": ("表格宽度", "百分比"),
    "table_header_bold": ("表头加粗", "preserve / bold / normal；默认 bold"),
    "table_smart_align": ("表格智能对齐（旧）", "已迁移至 table_cell_alignment"),
    "table_unified_borders": ("统一表格边框（旧）", "已迁移至 table_border_mode"),
    "table_alignment": ("表格整体位置", "preserve / left / center / right"),
    "table_cell_alignment": ("单元格文字对齐", "preserve / smart / left / center / right"),
    "table_remove_text_wrapping": ("取消表格文字环绕", "true/false；默认 false"),
    "table_border_mode": ("表格边框", "preserve / unified；底纹始终保留"),
    "table_border_size_pt": ("表格边框粗细", "pt"),
    "table_col_min_pct": ("列宽下限", "百分比"),
    "table_col_max_pct": ("列宽上限", "百分比"),
    "table_short_text_len": ("短文本对齐字数", "字符数"),
}


@dataclass
class InputRecord:
    source: Path
    relative: Path


@dataclass
class Job:
    source: Path
    output: Path


def _stderr_log(enabled):
    if not enabled:
        return None

    def log(message):
        print(message, file=sys.stderr)

    return log


def parse_value(raw):
    text = raw.strip()
    lowered = text.lower()
    if lowered in {"true", "yes", "on"}:
        return True
    if lowered in {"false", "no", "off"}:
        return False
    if lowered in {"null", "none"}:
        return None
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        return raw


def load_json_file(path):
    with Path(path).expanduser().open("r", encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, dict):
        raise ValueError(f"配置文件必须是 JSON 对象: {path}")
    return data


def normalize_config(config):
    config = normalize_format_options(config)
    if "blank_line_mode" not in config and "remove_blank_lines" in config:
        config["blank_line_mode"] = WordProcessor._normalize_blank_line_mode(
            None,
            remove_blank_lines=config.get("remove_blank_lines", True),
        )
    if "use_custom_english_font" not in config and config.get("use_times_new_roman"):
        config["use_custom_english_font"] = True
        config.setdefault("english_font", "Times New Roman")

    merged = dict(DEFAULT_CONFIG)
    merged.update(config)
    for key, default_value in DEFAULT_CONFIG.items():
        value = merged.get(key)
        if value is None or (isinstance(value, str) and not value.strip()):
            merged[key] = default_value
    return merged


def load_config(config_path=None, config_json=None):
    source = "内置默认配置"
    config = {}

    if config_path:
        path = Path(config_path).expanduser().resolve()
        config.update(normalize_format_options(load_json_file(path)))
        source = str(path)
    else:
        cwd_config = Path.cwd() / CONFIG_FILE_NAME
        if cwd_config.exists():
            config.update(normalize_format_options(load_json_file(cwd_config)))
            source = str(cwd_config.resolve())

    if config_json:
        inline_config = json.loads(config_json)
        if not isinstance(inline_config, dict):
            raise ValueError("--config-json 必须是 JSON 对象")
        config.update(normalize_format_options(inline_config))
        source += " + --config-json"

    return normalize_config(config), source


def apply_set_overrides(config, set_items):
    if not set_items:
        return
    for item in set_items:
        if "=" not in item:
            raise ValueError(f"--set 参数必须使用 key=value 形式: {item}")
        key, raw_value = item.split("=", 1)
        key = key.strip()
        if key not in DEFAULT_CONFIG and key not in LEGACY_FORMAT_KEYS:
            raise KeyError(f"未知配置项: {key}")
        config.update(normalize_format_options({key: parse_value(raw_value)}))


def apply_convenience_overrides(config, args):
    if getattr(args, "enable_table_formatting", False):
        config["enable_table_formatting"] = True
    if getattr(args, "disable_table_formatting", False):
        config["enable_table_formatting"] = False
    if getattr(args, "enable_custom_english_font", False):
        config["use_custom_english_font"] = True
    if getattr(args, "disable_custom_english_font", False):
        config["use_custom_english_font"] = False
    if getattr(args, "convert_floating_objects", False):
        config["convert_floating_objects"] = True
    if getattr(args, "disable_convert_floating_objects", False):
        config["convert_floating_objects"] = False
    if getattr(args, "media_single_line_spacing", False):
        config["media_single_line_spacing"] = True
    if getattr(args, "disable_media_single_line_spacing", False):
        config["media_single_line_spacing"] = False
    if getattr(args, "normalize_heading_levels", False):
        config["normalize_heading_levels"] = True
    if getattr(args, "disable_normalize_heading_levels", False):
        config["normalize_heading_levels"] = False
    if getattr(args, "detect_chapter_section", False):
        config["detect_chapter_section"] = True
    if getattr(args, "disable_detect_chapter_section", False):
        config["detect_chapter_section"] = False
    if getattr(args, "keep_source_extension", False):
        config["keep_source_extension"] = True
    if getattr(args, "disable_keep_source_extension", False):
        config["keep_source_extension"] = False
    if getattr(args, "merge_repeated_table_headers", False):
        config["merge_repeated_table_headers"] = True
    if getattr(args, "disable_merge_repeated_table_headers", False):
        config["merge_repeated_table_headers"] = False
    if getattr(args, "remove_cjk_spaces", False):
        config["remove_cjk_spaces"] = True
    if getattr(args, "disable_remove_cjk_spaces", False):
        config["remove_cjk_spaces"] = False
    if getattr(args, "use_builtin_styles", False):
        config["use_builtin_styles"] = True
    if getattr(args, "disable_builtin_styles", False):
        config["use_builtin_styles"] = False
    if getattr(args, "detect_article_title", False):
        config["detect_article_title"] = True
    if getattr(args, "disable_detect_article_title", False):
        config["detect_article_title"] = False
    if getattr(args, "clear_unused_styles", False):
        config["clear_unused_styles"] = True
    if getattr(args, "disable_clear_unused_styles", False):
        config["clear_unused_styles"] = False
    if getattr(args, "remove_headers_footers", False):
        config["remove_headers_footers"] = True
    if getattr(args, "disable_remove_headers_footers", False):
        config["remove_headers_footers"] = False
    if getattr(args, "english_font", None):
        config["english_font"] = args.english_font
        config["use_custom_english_font"] = True
    if getattr(args, "blank_line_mode", None):
        config["blank_line_mode"] = args.blank_line_mode


def load_config_with_overrides(args):
    config, source = load_config(getattr(args, "config", None), getattr(args, "config_json", None))
    preset_name = getattr(args, "preset", None)
    if preset_name:
        config = apply_preset(config, preset_name)
        source += f" + 快捷配置:{PRESET_GROUPS[preset_name]['label']}"
    apply_set_overrides(config, getattr(args, "set", None))
    apply_convenience_overrides(config, args)
    return normalize_config(config), source


def is_supported_file(path):
    path = Path(path)
    return path.is_file() and not path.name.startswith("~") and path.suffix.lower() in SUPPORTED_EXTENSIONS


def collect_records(paths, recursive=True):
    if not paths:
        raise ValueError("请提供至少一个输入文件或目录。")

    resolved_inputs = [Path(path).expanduser().resolve() for path in paths]
    include_root_prefix = len(resolved_inputs) > 1
    records = []

    for input_path in resolved_inputs:
        if input_path.is_file():
            if not is_supported_file(input_path):
                raise ValueError(f"不支持的文件格式: {input_path}")
            records.append(InputRecord(input_path, Path(input_path.name)))
            continue

        if input_path.is_dir():
            iterator = input_path.rglob("*") if recursive else input_path.glob("*")
            for file_path in sorted(iterator):
                if not is_supported_file(file_path):
                    continue
                rel = file_path.relative_to(input_path)
                if include_root_prefix:
                    rel = Path(input_path.name) / rel
                records.append(InputRecord(file_path, rel))
            continue

        raise FileNotFoundError(f"输入路径不存在: {input_path}")

    if not records:
        raise FileNotFoundError("未找到可处理的文件。支持格式: doc, docx, wps, txt, md")
    return records


def formatted_relative_path(relative, extension='.docx'):
    """输出沿用原文件名（只替换扩展名），不再追加 _formatted 后缀。"""
    return relative.with_name(f"{relative.stem}{extension}")


def unique_path(path, seen, source=None):
    """重名时追加序号；同时避开源文件本身，保证不覆盖原始文件。"""
    candidate = path
    counter = 2
    while candidate in seen or (source is not None and candidate == source):
        candidate = path.with_name(f"{path.stem}_{counter}{path.suffix}")
        counter += 1
    seen.add(candidate)
    return candidate


def build_jobs(input_paths, output_arg, recursive=True, config=None):
    records = collect_records(input_paths, recursive=recursive)
    output_path = Path(output_arg).expanduser().resolve() if output_arg else None
    config = config or {}

    if len(records) == 1 and records[0].source.is_file():
        source = records[0].source
        extension = output_extension_for(config, source)
        if output_path is None:
            output = source.with_name(f"{source.stem}{extension}")
        elif output_path.suffix.lower() in (".docx", ".txt", ".md"):
            output = output_path.with_suffix(extension)
        else:
            output = output_path / f"{source.stem}{extension}"
        if output == source:
            output = unique_path(output, set(), source)
        return [Job(source, output)]

    if output_path is None:
        first = Path(input_paths[0]).expanduser().resolve()
        if len(input_paths) == 1 and first.is_dir():
            output_dir = first.parent / f"{first.name}_formatted"
        else:
            output_dir = Path.cwd() / "wfp_formatted"
    else:
        if output_path.suffix.lower() in (".docx", ".txt", ".md"):
            raise ValueError("多文件或目录输入时，--output 必须是输出目录，不能是单个文件。")
        output_dir = output_path

    jobs = []
    seen = set()
    for record in records:
        extension = output_extension_for(config, record.source)
        target = output_dir / formatted_relative_path(record.relative, extension)
        jobs.append(Job(record.source, unique_path(target, seen, record.source)))
    return jobs


def format_paths(args):
    input_paths = []
    if args.inputs:
        input_paths.extend(args.inputs)
    input_paths.extend(args.paths or [])

    try:
        config, config_source = load_config_with_overrides(args)
    except Exception as exc:
        print(f"配置加载失败: {exc}", file=sys.stderr)
        return 1
    log = _stderr_log(args.verbose)
    if log:
        log(f"使用配置: {config_source}")

    try:
        jobs = build_jobs(
            input_paths, args.output, recursive=not args.no_recursive, config=config
        )
    except Exception as exc:
        print(str(exc), file=sys.stderr)
        return 1

    com_initialized = _initialize_com_for_thread(log)
    failures = []
    skipped = []
    try:
        with WPSAppManager(log) as com_mgr:
            processor = WordProcessor(
                config,
                log,
                com_manager=com_mgr,
                soffice_path=args.soffice,
                soffice_timeout=args.soffice_timeout,
            )
            for index, job in enumerate(jobs, start=1):
                try:
                    if log:
                        log(f"开始处理 {index}/{len(jobs)}: {job.source}")
                    job.output.parent.mkdir(parents=True, exist_ok=True)
                    processor.format_document(str(job.source), str(job.output))
                    print(str(job.output.resolve()))
                except LegacyConversionUnavailable as exc:
                    skipped.append(job.source)
                    print(f"已跳过: {job.source}: {exc}", file=sys.stderr)
                except Exception as exc:  # CLI should continue directory batches.
                    failures.append((job.source, exc))
                    print(f"处理失败: {job.source}: {exc}", file=sys.stderr)
                finally:
                    processor._cleanup_temp_files()
    finally:
        _uninitialize_com_for_thread(com_initialized, log)

    if skipped:
        print(f"已跳过 {len(skipped)} 个旧格式文件。", file=sys.stderr)
    if failures:
        print(f"完成，但有 {len(failures)} 个文件失败。", file=sys.stderr)
        return 1
    return 0


def show_config(args):
    config, source = load_config_with_overrides(args)
    payload = {
        "config_source": source,
        "version": __version__,
        "config_file_auto_load": str((Path.cwd() / CONFIG_FILE_NAME).resolve()),
        "supported_inputs": sorted(SUPPORTED_EXTENSIONS),
        "output": "单文件默认输出 .docx；开启 keep_source_extension 后 txt/md 输出保持源后缀；多文件或目录输出到目录，目录输入会递归保留原目录结构。",
        "legacy_conversion": ".doc/.wps 在 Windows 优先使用 WPS/Word COM；macOS/Kylin/Linux 或 COM 失败时尝试 LibreOffice soffice；macOS/Kylin/Linux 未安装 LibreOffice 时会跳过旧格式文件。",
        "font_size_names": {str(key): value for key, value in FONT_SIZE_NAMES.items()},
        "blank_line_modes": BLANK_LINE_MODE_OPTIONS,
        "preset_groups": {
            key: {"label": group["label"], "description": group["description"],
                  "values": group["values"]}
            for key, group in PRESET_GROUPS.items()
        },
        "optional_features": [
            "convert_auto_numbering=true 非 Windows 识别自动编号并转换为文字（默认开启，含表格；不支持的编号保留并记录警告）",
            "enable_table_formatting=true 启用表格内容自动调整",
            "use_custom_english_font=true 并设置 english_font，可单独指定数字和字母字体，默认 Times New Roman",
            "convert_floating_objects=true 浮动式图片/嵌入对象/表格改为插入式",
            "media_single_line_spacing=true 含图片/嵌入对象的段落改为单倍行距",
            "normalize_heading_levels=true 相同格式标题归并等级并补齐跳级（需 set_outline=true）",
            "detect_chapter_section=true 第X章/第X节识别为 1/2 级标题，编号标题整体顺延",
            "keep_source_extension=true txt/md 输出保持源文件后缀，应用全部非格式化清洗，Word 专属排版跳过",
            "merge_repeated_table_headers=true 合并相邻且表头相同的表格，去除重复表头行",
            "remove_cjk_spaces=true 去除中文与中文/英文/数字之间的空格，保留英文之间与数字之间的空格",
            "clear_unused_styles=true 清除文档中未被引用的自定义（非内置）样式（默认开启）",
            "remove_headers_footers=true 删除各节的页眉页脚内容",
            "first_line_indent_mode=smart/preserve/all 智能缩进（保护抬头与特殊布局）/ 保留原有顶格 / 全部首行缩进",
            "h3_font/h3_size/h3_bold 与 enumeration_bold_mode 控制三级标题样式及“一是、二是”分项加粗",
            "enable_signature_formatting=true 仅对确认的单一机关署名与日期做落款排版，未确认时保留原布局",
        ],
        "config": {},
    }
    for key, value in config.items():
        name, note = CONFIG_DESCRIPTIONS.get(key, (key, ""))
        payload["config"][key] = {"value": value, "name": name, "note": note}
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    return 0


def save_config(args):
    config, source = load_config_with_overrides(args)
    output = Path(args.output or CONFIG_FILE_NAME).expanduser().resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    with open(output, "w", encoding="utf-8") as f:
        json.dump(config, f, ensure_ascii=False, indent=2)
        f.write("\n")
    print(str(output))
    print(
        "提示：配置已保存。还可按需启用表格内容自动调整或自定义数字和字母字体"
        "（默认 Times New Roman）；修改后可再次运行 format 重新转换。",
        file=sys.stderr,
    )
    if getattr(args, "verbose", False):
        print(f"配置来源: {source}", file=sys.stderr)
    return 0


def install_help(_args):
    print(INSTALL_HELP_TEXT)
    return 0


def run_tests(_args):
    from wfp_tests import main as test_main

    return test_main([])


def add_config_override_args(parser):
    parser.add_argument("--config", help="JSON 配置文件路径；未指定时自动读取当前目录 wfp_config.json")
    parser.add_argument("--config-json", help="内联 JSON 配置对象，会覆盖配置文件中的同名字段")
    parser.add_argument("--set", action="append", help="覆盖单个配置项，格式 key=value，可重复使用")
    parser.add_argument("--enable-table-formatting", action="store_true", help="启用表格内容自动调整")
    parser.add_argument("--disable-table-formatting", action="store_true", help="关闭表格内容自动调整")
    parser.add_argument("--enable-custom-english-font", action="store_true", help="启用数字和字母单独字体")
    parser.add_argument("--disable-custom-english-font", action="store_true", help="关闭数字和字母单独字体")
    parser.add_argument("--english-font", help="数字和字母字体；设置后会自动启用 use_custom_english_font")
    parser.add_argument("--convert-floating-objects", action="store_true", help="浮动式图片/嵌入对象/表格改为插入式")
    parser.add_argument("--disable-convert-floating-objects", action="store_true", help="关闭浮动对象转插入式")
    parser.add_argument("--media-single-line-spacing", action="store_true", help="含图片/嵌入对象的段落改为单倍行距")
    parser.add_argument("--disable-media-single-line-spacing", action="store_true", help="关闭图片行单倍行距")
    parser.add_argument("--normalize-heading-levels", action="store_true", help="合并相同格式标题等级并补齐跳级")
    parser.add_argument("--disable-normalize-heading-levels", action="store_true", help="关闭标题等级合并优化")
    parser.add_argument("--detect-chapter-section", action="store_true", help="把第X章/第X节识别为 1/2 级标题，其后编号标题整体顺延")
    parser.add_argument("--disable-detect-chapter-section", action="store_true", help="关闭章/节层级识别")
    parser.add_argument("--keep-source-extension", action="store_true", help="txt/md 输出保持源文件后缀，仅做多余空格清理（排版清洗预设默认开启）")
    parser.add_argument("--disable-keep-source-extension", action="store_true", help="关闭保持源文件后缀，统一输出 docx")
    parser.add_argument("--merge-repeated-table-headers", action="store_true", help="合并相邻且表头相同的表格，去除重复表头（排版清洗预设默认开启）")
    parser.add_argument("--disable-merge-repeated-table-headers", action="store_true", help="关闭相同表头连续表格合并")
    parser.add_argument("--remove-cjk-spaces", action="store_true", help="去除中文与中文/英文/数字之间的多余空格（排版清洗预设默认开启）")
    parser.add_argument("--disable-remove-cjk-spaces", action="store_true", help="关闭中英文/数字间多余空格清理")
    parser.add_argument("--use-builtin-styles", action="store_true", help="用内置标准样式（正文/标题 1~4）统一同级文字（默认开启）")
    parser.add_argument("--disable-builtin-styles", action="store_true", help="关闭标准样式统一，改用逐段直接格式")
    parser.add_argument("--detect-article-title", action="store_true", help="识别“第X条”为条标题并在条后分段（默认开启）")
    parser.add_argument("--disable-detect-article-title", action="store_true", help="关闭条标题识别")
    parser.add_argument("--clear-unused-styles", action="store_true", help="清除文档中未被引用的自定义（非内置）样式（默认开启）")
    parser.add_argument("--disable-clear-unused-styles", action="store_true", help="关闭清除未使用样式")
    parser.add_argument("--remove-headers-footers", action="store_true", help="删除各节的页眉页脚内容")
    parser.add_argument("--disable-remove-headers-footers", action="store_true", help="关闭删除页眉页脚")
    parser.add_argument(
        "--preset", choices=sorted(PRESET_GROUPS),
        help="快捷配置组：format=公文格式排版，clean=排版清洗（在 --set 之前生效，可被后续参数覆盖）",
    )


def extract_config(args):
    from wfp_extract import LABELS, extract

    try:
        base, source = load_config(args.config)
        output = Path(args.output).expanduser().resolve() if args.output else None
        paths = [Path(p).expanduser() for p in args.paths]
        if output and (output.suffix.lower() != '.json' or
                       any(output == p.resolve() or (output.exists() and p.exists() and output.samefile(p))
                           for p in paths)):
            raise ValueError("输出必须是独立的 JSON 文件")
        report = extract(paths, soffice=args.soffice, timeout=args.soffice_timeout,
                         log=_stderr_log(args.verbose))
        for error in report.errors:
            print(f"跳过 {error}", file=sys.stderr)
        if not report.samples:
            raise ValueError("没有可分析的样本文档，未生成配置")
        print(f"有效 {len(report.samples)} 份，重复 {len(report.duplicates)} 份，"
              f"经转换 {len(report.converted)} 份。未提取项使用 {source}", file=sys.stderr)
        if report.converted:
            print("旧格式转换可能影响样式，请复核。", file=sys.stderr)
        for key, label in LABELS.items():
            _, state = report.candidate(key)
            if args.verbose or state not in ('推荐', '未识别'):
                print(f"{label}（{state}） {report.describe(key)}", file=sys.stderr)
        payload = json.dumps(report.config(base), ensure_ascii=False, indent=2)
        if output:
            output.write_text(payload + '\n', encoding='utf-8')
        else:
            print(payload)
        return 0
    except (OSError, TypeError, ValueError) as exc:
        print(f"提取失败：{exc}", file=sys.stderr)
        return 1


def build_parser():
    parser = argparse.ArgumentParser(
        description="Word Formatter Pro CLI：将 doc/docx/wps/txt/md 按公文排版规则格式化为 docx。"
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    subparsers = parser.add_subparsers(dest="command", required=True)

    extract = subparsers.add_parser("extract-config", help="从一份或多份公文提取排版配置（实验性）")
    extract.add_argument("paths", nargs="+", help="DOCX、DOC 或 WPS 样本文件")
    extract.add_argument("-o", "--output", help="配置 JSON 输出路径，省略时输出到标准输出")
    extract.add_argument("--config", help="未识别项采用的基础配置，默认沿用 CLI 配置加载规则")
    extract.add_argument("--soffice", help="LibreOffice soffice 路径")
    extract.add_argument("--soffice-timeout", type=int, default=120, help="旧格式单文件转换超时秒数")
    extract.add_argument("-v", "--verbose", action="store_true", help="在 stderr 显示各项票数及转换日志")
    extract.set_defaults(func=extract_config)

    fmt = subparsers.add_parser("format", help="格式化单文件、多文件或目录")
    fmt.add_argument("paths", nargs="*", help="输入文件或目录，可一次传入多个")
    fmt.add_argument("-i", "--input", dest="inputs", action="append", help="输入文件或目录，可重复")
    fmt.add_argument("-o", "--output", help="输出文件或目录；目录输入会保留原目录结构")
    add_config_override_args(fmt)
    fmt.add_argument(
        "--blank-line-mode",
        choices=BLANK_LINE_MODE_OPTIONS,
        help="覆盖 TXT/MD 空行处理模式",
    )
    fmt.add_argument("--no-recursive", action="store_true", help="目录输入时不递归扫描")
    fmt.add_argument("--soffice", help="LibreOffice soffice 可执行文件路径；未指定时自动查找")
    fmt.add_argument("--soffice-timeout", type=int, default=120, help="LibreOffice 单文件转换超时秒数")
    fmt.add_argument("-v", "--verbose", action="store_true", help="输出详细处理日志到 stderr")
    fmt.set_defaults(func=format_paths)

    show = subparsers.add_parser("show-config", help="显示当前配置、默认配置说明和可选增强项")
    add_config_override_args(show)
    show.set_defaults(func=show_config)

    save = subparsers.add_parser("save-config", help="保存配置到当前目录 wfp_config.json 或指定路径")
    add_config_override_args(save)
    save.add_argument("-o", "--output", help="输出 JSON 配置文件路径，默认 ./wfp_config.json")
    save.add_argument("-v", "--verbose", action="store_true", help="输出配置来源到 stderr")
    save.set_defaults(func=save_config)

    subparsers.add_parser("install-help", help="显示 LibreOffice 安装提示").set_defaults(func=install_help)
    subparsers.add_parser("test", help="运行内置单元测试").set_defaults(func=run_tests)

    return parser


def main(argv=None):
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8")
    parser = build_parser()
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
