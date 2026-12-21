#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""Watermarker-Air: 高性能、事务安全的 Sigil EPUB 图片批量水印插件。"""

import atexit
import copy
import html
import inspect
import json
import locale
import math
import mimetypes
import os
import posixpath
import queue
import re
import subprocess
import sys
import tempfile
import threading
import time
import tkinter as tk
import traceback
from collections import OrderedDict, deque
from concurrent.futures import Future, ThreadPoolExecutor
from dataclasses import dataclass
from html.parser import HTMLParser
from io import BytesIO
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable, Deque, Dict, Iterable, List, Optional, Set, Tuple
from urllib.parse import quote, unquote

# ==========================================
# 1. 插件路径、常量与第三方依赖环境初始化
# ==========================================
APP_VERSION = "V1.6.0"
_PLUGIN_DIR = Path(__file__).resolve().parent
_VENDOR_DIR = _PLUGIN_DIR / "vendor"

# 保存 Windows DLL 目录句柄，避免被 GC 回收导致动态库加载失效
_DLL_DIR_HANDLES: List[Any] = []

# HTML5 空元素（无需闭合标签，不应长期驻留解析栈）
_VOID_ELEMENTS: Set[str] = {
    "area", "base", "br", "col", "embed", "hr", "img", "image",
    "input", "link", "meta", "param", "source", "track", "wbr",
}

# 格式映射: format_key -> (PIL 保存格式, 标准扩展名, EPUB MIME 类型)
_FORMAT_INFO: Dict[str, Tuple[str, str, str]] = {
    "jpg": ("JPEG", "jpg", "image/jpeg"),
    "jpeg": ("JPEG", "jpeg", "image/jpeg"),
    "png": ("PNG", "png", "image/png"),
    "webp": ("WEBP", "webp", "image/webp"),
}

_FORMAT_TO_MIME: Dict[str, str] = {
    "JPEG": "image/jpeg",
    "JPG": "image/jpeg",
    "PNG": "image/png",
    "WEBP": "image/webp",
    "GIF": "image/gif",
    "BMP": "image/bmp",
    "TIFF": "image/tiff",
    "SVG": "image/svg+xml",
}

_MIME_MAP: Dict[str, str] = {
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "jfif": "image/jpeg",
    "png": "image/png",
    "apng": "image/apng",
    "webp": "image/webp",
    "gif": "image/gif",
    "svg": "image/svg+xml",
    "bmp": "image/bmp",
    "tif": "image/tiff",
    "tiff": "image/tiff",
    "ico": "image/x-icon",
    "avif": "image/avif",
}

_SUPPORTED_OUTPUT_FORMATS: Set[str] = {"keep", "jpg", "jpeg", "png", "webp"}
_SUPPORTED_TARGET_FORMATS: Set[str] = {"jpg", "jpeg", "png", "webp"}
_SUPPORTED_UNITS: Set[str] = {"px", "percent"}
_SUPPORTED_X_ORIGINS: Set[str] = {"left", "right"}
_SUPPORTED_Y_ORIGINS: Set[str] = {"top", "bottom"}

# 词法级 HTML/XML/SVG/CSS 正则与状态机常量（防止误改注释、正文文本或普通字符串）
_TAG_ATTR_BODY = r'(?:[^>"\']|"[^"]*"|\'[^\']*\')*'
_NON_SELF_CLOSING_ATTR_BODY = r'(?:[^>"\'/]|"[^"]*"|\'[^\']*\'|/(?!>))*'
_RE_META_TAG = re.compile(
    rf'<(?:[a-zA-Z0-9_-]+:)?meta(?=[\s/>]){_TAG_ATTR_BODY}>',
    re.IGNORECASE | re.DOTALL,
)
_RE_META_TOKEN = re.compile(
    r'(?P<comment><!--.*?-->)|' + _RE_META_TAG.pattern,
    re.IGNORECASE | re.DOTALL,
)
_RE_TAG_OPEN = re.compile(r'^<[a-zA-Z0-9_:-]+')
_RE_TAG_ATTR_NEXT = re.compile(
    r'(\s*)([a-zA-Z_:][a-zA-Z0-9_.:-]*)(?:(\s*=\s*)(?:(["\'])(.*?)\4|([^\s"\'=<>`/]+)))?',
    re.DOTALL,
)
_RE_TAG_CLOSE = re.compile(r'^\s*/?>$')
_RE_REF_TAG = re.compile(
    rf'<(?:[a-zA-Z0-9_-]+:)?(?:img|image|feimage|source|a|video|object|link|embed|input)(?=[\s/>]){_TAG_ATTR_BODY}>',
    re.IGNORECASE | re.DOTALL,
)
_RE_IMG_REF_ATTR_NAME = re.compile(
    r'^(?:src|(?:[a-zA-Z0-9_-]+:)?href|poster|data)$', re.IGNORECASE
)
_SVG_URL_ATTR_NAMES = frozenset((
    "fill", "stroke", "filter", "mask", "clip-path",
    "marker-start", "marker-mid", "marker-end", "marker",
    "cursor", "shape-outside",
))
_RE_HTML_TOKEN = re.compile(
    r'(?P<comment><!--.*?-->)'
    r'|(?P<cdata><!\[CDATA\[.*?\]\]>)'
    r'|(?P<style><(?P<stag>(?:[a-zA-Z0-9_-]+:)?style)(?=[\s>])'
    + _NON_SELF_CLOSING_ATTR_BODY
    + r'>)(?P<style_body>.*?)(?P<style_end></(?P=stag)\s*>)'
    r'|(?P<script><(?P<sctag>(?:[a-zA-Z0-9_-]+:)?script)(?=[\s>])'
    + _NON_SELF_CLOSING_ATTR_BODY
    + r'>.*?</(?P=sctag)\s*>)'
    r'|(?P<tag><[a-zA-Z][a-zA-Z0-9_:-]*(?=[\s/>])'
    + _TAG_ATTR_BODY
    + r'>)',
    re.IGNORECASE | re.DOTALL,
)
_RE_XML_ENC_BYTES = re.compile(rb'^\s*<\?xml[^>]*encoding=["\']([^"\']+)["\']', re.IGNORECASE)
_RE_XML_ENC_STR = re.compile(r'(^\s*<\?xml[^>]*?\bencoding=["\'])([^"\']+)(["\'])', re.IGNORECASE)
_RE_CSS_CHARSET_BYTES = re.compile(rb'^\s*@charset\s+["\']([^"\']+)["\']\s*;', re.IGNORECASE)
_RE_CSS_CHARSET_STR = re.compile(r'(^\s*@charset\s+["\'])([^"\']+)(["\']\s*;)', re.IGNORECASE)
_RE_CSS_ESCAPE = re.compile(
    r'\\(?:(?P<newline>\r\n|[\n\r\f])|(?P<hex>[0-9a-fA-F]{1,6})(?:\r\n|[ \t\r\n\f])?|(?P<char>[^\r\n\f0-9a-fA-F]))'
)
_RE_XML_QUOTE_ENTITY = re.compile(r'&(?:quot|apos|#34|#x22|#39|#x27);', re.IGNORECASE)
_CSS_WHITESPACE = frozenset((" ", "\t", "\n", "\r", "\f"))
_HEX_DIGITS = frozenset("0123456789abcdefABCDEF")


def setup_environment() -> None:
    """初始化 vendor 依赖路径及 Windows DLL 搜索目录。"""
    _VENDOR_DIR.mkdir(parents=True, exist_ok=True)

    vendor_path = str(_VENDOR_DIR)
    if vendor_path not in sys.path:
        sys.path.insert(0, vendor_path)

    if sys.platform == "win32" and hasattr(os, "add_dll_directory"):
        try:
            _DLL_DIR_HANDLES.append(os.add_dll_directory(vendor_path))
            for item in _VENDOR_DIR.iterdir():
                if item.is_dir() and (
                    item.name.endswith(".libs") or item.name == "imagequant"
                ):
                    _DLL_DIR_HANDLES.append(os.add_dll_directory(str(item)))
        except OSError:
            pass


setup_environment()


# ==========================================
# 1.5 多语言国际化支持 (Sigil UI Language Standard)
# ==========================================
_UI_LANG: str = "en"

_TRANSLATIONS: Dict[str, Dict[str, str]] = {
    "zh": {
        # 依赖与环境检查
        "dep_pillow_low": "Pillow 版本过低 (当前 {ver}，需 >= 8.0.0)",
        "dep_pillow_codecs": "当前 Pillow 缺少必要编解码器支持：{codecs}",
        "dep_pillow_failed": "Pillow 加载或 ABI 校验失败：{exc}",
        "dep_iq_no_api": "imagequant 缺少 quantize_pil_image 接口（版本不兼容）",
        "dep_iq_missing": "未安装可选库 imagequant（{exc}）",
        "dep_iq_abi": "imagequant 原生依赖或接口不兼容（{exc}）",
        "dep_resvg_import": "无法导入 resvg-py（{exc}），SVG 水印渲染需要安装该组件。",
        "dep_resvg_not_callable": "resvg_py.svg_to_bytes 不可调用，请检查 resvg-py 版本。",
        "dep_resvg_sig": "resvg_py.svg_to_bytes 接口签名不兼容：{sig}",
        "dep_resvg_abi": "调用 resvg-py 渲染 SVG 失败（可能存在 ABI 或版本不兼容）：{exc}",
        "dep_resvg_render": "SVG 水印渲染失败：{exc}",
        "dep_wm_load_failed": "无法加载水印图片：{exc}",
        # 配置校验与持久化
        "cfg_save_failed": "无法保存配置文件：{exc}",
        "cfg_must_dict": "配置项 '{field}' 必须是 JSON 对象（字典）。",
        "cfg_must_list": "配置项 '{field}' 必须是字符串数组（list）。",
        "cfg_list_item_str": "配置项 '{field}[{idx}]' 必须是字符串，当前类型为 {typ}。",
        "cfg_must_int": "配置项 '{field}' 必须是整数，当前值为 {val!r}。",
        "cfg_int_range": "配置项 '{field}' 超出有效范围 [{min_val}, {max_val}]，当前值为 {val}。",
        "cfg_must_num": "配置项 '{field}' 必须是数值，当前值为 {val!r}。",
        "cfg_must_finite": "配置项 '{field}' 必须是有限数值，当前值为 {val!r}。",
        "cfg_float_range": "配置项 '{field}' 超出有效范围 [{min_val}, {max_val}]，当前值为 {val}。",
        "cfg_must_str_enum": "配置项 '{field}' 必须是字符串，可选值为：{allowed}。",
        "cfg_invalid_enum": "配置项 '{field}' 值 '{val}' 无效，可选值为：{allowed}。",
        "cfg_webp_unsupported": "当前 Pillow 未编入 WebP 支持，无法输出 WebP 格式。",
        "cfg_json_syntax": "配置文件 JSON 语法错误：{exc}",
        "cfg_read_failed": "无法读取配置文件：{exc}",
        "cfg_invalid_root": "配置文件内容为空或格式无效，应为 JSON 对象结构。",
        "cfg_target_empty": "配置项 'process.target_formats' 不能为空。",
        "cfg_target_unsupported": "配置项 'process.target_formats' 包含不支持的格式 '{fmt}'，可选值为：{allowed}。",
        "cfg_wm_filename_empty": "配置项 'watermark.image_filename' 必须是非空字符串。",
        "cfg_wm_not_found": "找不到水印图片：{path}\n请确保文件存在且配置路径正确。",
        "cfg_default_created": "配置文件不存在，已在 Sigil plugins_prefs 目录生成默认 JSON 配置：\n{path}\n请在配置窗口检查水印图片与黑名单规则后保存。",
        # 图片处理警告与跳过提示
        "warn_no_imagecms": "当前 Pillow 缺少 ImageCms 支持，无法校验或转换 ICC 色彩配置，已剥离（色彩信息未保留）",
        "warn_icc_parse": "嵌入的 ICC 色彩配置无法解析，已剥离（色彩信息未保留）",
        "warn_icc_convert": "ICC 色彩配置（{space}）转换为 sRGB 失败（{exc}），已剥离（色彩信息未保留）",
        "warn_icc_mismatch": "ICC 色彩空间（{space}）与图像模式（{mode}）及输出 RGB 模式不一致，已剥离（色彩信息未保留）",
        "skip_animated": "多帧动画图片（共 {frames} 帧），已跳过处理以防丢帧",
        "err_no_webp_encoder": "当前 Pillow 未编入 WebP 编码器，无法保存 WebP 图片。",
        # 配置编辑器窗口
        "cfg_dlg_title": "⚙️ Watermarker-Air 配置单",
        "tab_basic": "基础与输出",
        "lbl_threads": "并发线程数 (1~32):",
        "lbl_output_fmt": "输出图片格式:",
        "lbl_output_fmt_hint": "keep = 保持原图格式；选择其他格式时将按事务安全流程自动同步 OPF 清单及 XHTML/SVG/CSS 引用",
        "lbl_quality": "输出质量 (1~100):",
        "lbl_target_fmts": "待处理目标格式:",
        "tab_watermark": "水印样式",
        "lbl_wm_path": "水印图片路径:",
        "btn_browse": "浏览...",
        "lbl_wm_width": "水印宽度:",
        "lbl_x_margin": "水平边距 (X):",
        "lbl_y_margin": "垂直边距 (Y):",
        "lbl_opacity": "不透明度 (0.0~1.0):",
        "lbl_rotation": "旋转角度 (-360~360):",
        "tab_filter": "黑名单过滤",
        "lbl_filter_hint": "多项请用英文逗号或换行分隔：",
        "lbl_ex_html": "排除章节 (exclude_html):",
        "lbl_ex_imgs": "排除图片 (exclude_images):",
        "lbl_ex_cls": "排除类名 (exclude_classes):",
        "lbl_ex_tags": "排除标签 (exclude_tags):",
        "btn_open_json": "📄 外部编辑 JSON",
        "btn_save_apply": "💾 保存并生效",
        "btn_cancel": "取消",
        "dlg_select_wm": "选择水印图片",
        "ft_supported_wm": "支持的水印图片",
        "ft_all_files": "所有文件",
        "title_error": "错误",
        "err_open_cfg": "无法打开配置文件：{exc}",
        "err_no_target_fmt": "请至少勾选一种待处理目标格式！",
        "err_empty_wm_path": "水印图片路径不能为空！",
        "dep_resvg_title": "⚠️ SVG 水印组件缺失",
        "dep_resvg_headline_selected": "当前选择了 SVG 水印，但未安装或无法加载 resvg-py 组件。",
        "dep_resvg_headline_config": "当前配置使用了 SVG 水印，但未安装或无法加载 resvg-py 组件。",
        "title_invalid_cfg": "配置无效",
        "title_saved": "已保存",
        "msg_saved": "配置已保存至 Sigil plugins_prefs 并立即生效！",
        # 主窗口
        "lbl_select_chapters": "📚 选择需要扫描的 HTML 章节",
        "lbl_select_chapters_hint": "按住 Ctrl 或 Shift 选择多个章节（Ctrl+A 全选）",
        "col_id": "节点标识 (ID)",
        "col_href": "文件路径 (Href)",
        "btn_open_config": "⚙️ 唤起配置单",
        "btn_scan_process": "🚀 扫描并处理",
        "btn_confirm_run": "✅ 确认并执行",
        "btn_processing": "⏳ 正在处理中",
        "btn_no_images": "🚫 无可处理图片",
        "btn_unavailable": "🚫 暂不可处理",
        "chk_secondary_confirm": "🔍 图片二次确认",
        "title_in_progress": "处理正在进行中",
        "msg_confirm_close": "水印处理尚未完成，此时关闭窗口将中止任务并放弃本次插件会话中的全部修改。\n\n确定要中止并退出吗？",
        "reason_no_images": "当前电子书未检测到图片，已禁用开始处理功能（仍可点击左侧唤起配置单）",
        "reason_no_chapters": "当前电子书未检测到 HTML 章节，已禁用开始处理功能（仍可点击左侧唤起配置单）",
        "reason_wm_not_ready_default": "水印图片或配置未就绪",
        "reason_wm_not_ready": "配置/水印未就绪（{brief}），请点击左侧「唤起配置单」修正",
        "status_ready_prefix": "{prefix}（当前输出模式: {fmt}）",
        "status_ready": "就绪（当前输出模式: {fmt}）",
        "prefix_cfg_reloaded": "配置已更新并生效",
        "err_empty_bytes": "读取到空字节数据",
        "err_read_img": "读取图片失败 {uid}: {exc}",
        "status_processing": "正在处理并暂存: {done} / {total} 张",
        "err_stage_img": "暂存图片失败 {uid}: {exc}",
        "log_skip_animated": "跳过动画图片 {name}: {reason}",
        "err_render_img": "渲染图片失败 {uid}: {exc}",
        "status_aborted": "处理中止（原电子书未修改）",
        "title_aborted": "处理中止",
        "msg_aborted": "有 {count} 张图片处理失败，为保护电子书完整性已自动取消本批次写入：\n\n{details}",
        "status_committing": "正在原子化提交变更并校验 EPUB 清单与引用...",
        "msg_commit_failed": "提交变更时发生严重错误，关闭窗口后 Sigil 将自动丢弃本次所有变更以保护原电子书：\n\n{exc}",
        "status_commit_failed": "提交失败，关闭窗口将丢弃变更",
        "title_commit_failed": "提交失败（已自动回滚保护）",
        "status_done": "处理完成",
        "summary_converted": "🔄 跨格式转换并同步 OPF: {count} 张（更新 {xhtml} 个 XHTML/SVG / {css} 个 CSS）",
        "summary_animated": "🎞️ 跳过动画图片（防丢帧）: {count} 张",
        "summary_color_warn": "🎨 色彩信息未保留（已剥离不匹配 ICC）: {count} 张",
        "title_done": "处理完成",
        "msg_done": "批量水印添加完毕！\n\n✅ 成功打上水印: {success} 张\n🛑 跳过或被拦截: {skipped} 张{extra}\n\n详细名单请查看 Sigil 控制台输出。",
        "title_finished": "完成",
        "msg_no_matching_images": "当前节点下未找到符合条件的图片，或图片已全部被黑名单拦截。",
        "reason_iq_missing_short": "未安装 imagequant",
        "dep_iq_title": "ℹ️ 可选压缩组件提醒",
        "dep_iq_headline": "未检测到可用的 imagequant，PNG 将降级使用 Pillow 标准无损压缩。",
        "status_preflight": "正在执行 Fail-Closed 预检...",
        "status_preflight_failed": "预检失败（原电子书未修改）",
        "title_preflight_failed": "安全预检未通过",
        "msg_preflight_failed": "为防止跨格式转换导致引用断裂，已中止本次处理：\n\n{exc}",
        # 控制台报告
        "report_header": "【水印处理报告】",
        "report_success": "\n✅ 处理成功的文件 ({count}个):",
        "report_none": "  (无)",
        "report_converted": "\n🔄 跨格式转换与清单同步 ({count}个):",
        "report_synced_refs": "  - 已同步引用: {xhtml} 个 XHTML/SVG, {css} 个 CSS",
        "report_cover_updated": "，已更新 OPF 封面元数据",
        "report_animated": "\n🎞️ 跳过的动画图片（防丢帧，共 {count} 个）:",
        "report_color_warn": "\n🎨 色彩信息未保留提醒（共 {count} 个）:",
        "report_skipped": "\n🛑 拦截/略过的文件 ({count}个):",
        "report_anim_suffix": " [动画跳过: {note}]",
        # 章节扫描与阶段二
        "err_chapter_empty": "章节 '{name}' 返回空数据",
        "status_scan_failed": "章节扫描失败，已恢复界面",
        "title_scan_failed": "扫描失败",
        "msg_scan_failed": "扫描所选 HTML 章节时发生异常，未修改电子书：\n\n{exc}",
        "status_scanning": "正在扫描章节: {done} / {total}",
        "log_scan_failed": "扫描章节失败: {exc}",
        "title_phase2_suffix": " - 目标确认阶段",
        "lbl_phase2_title": "🎯 核对并确认待处理的图片清单",
        "lbl_phase2_hint": "已自动勾选通过黑名单过滤的待处理图片，可按需增减选择",
        "status_phase2": "共找到 {total} 张图片，默认选中 {selected} 张待处理",
        "title_notice": "提示",
        "msg_select_chapter_first": "请先在列表中选择需要扫描配图的章节！",
        "msg_select_image_first": "未选择任何需要处理的图片，请重新选择或关闭窗口！",
        # 依赖引导弹窗与入口
        "dep_title_default": "⚠️ 插件环境异常",
        "dep_headline_default": "由于缺失必要的核心组件，插件无法启动。",
        "dep_reason_blocking": "具体拦截原因",
        "dep_reason_fallback": "降级原因",
        "dep_hint_blocking": "安装完毕后重新启动本插件即可。",
        "dep_hint_fallback": "你也可以直接点击下方按钮继续使用降级方案，或稍后安装以获得更优的 PNG 压缩体积。",
        "dep_info_body": "{reason_prefix}: {err_msg}\n\n请按下 Win+R 打开 [cmd] 命令行 (macOS 请使用终端)，\n复制并执行下方的自动安装指令将组件装入插件目录中：\n{extra_hint}",
        "title_copied": "已复制",
        "msg_copied": "命令已复制到剪贴板！\n\n请打开命令行界面右键粘贴并回车执行。\n安装完毕后重新启动本插件即可。",
        "btn_copy_cmd": "📋 一键复制安装指令",
        "btn_continue_fallback": "继续使用降级方案",
        "btn_close": "关闭",
        "log_resvg_missing": "【SVG 渲染组件缺失】{exc}",
        "log_config_guide": "【配置引导】{exc}",
        "msg_run_in_sigil": "请在 Sigil 中运行插件。",
    },
    "en": {
        # Dependencies & environment checks
        "dep_pillow_low": "Pillow version is too old (current: {ver}, required: >= 8.0.0)",
        "dep_pillow_codecs": "Current Pillow build is missing required codecs: {codecs}",
        "dep_pillow_failed": "Pillow load or ABI check failed: {exc}",
        "dep_iq_no_api": "imagequant is missing quantize_pil_image (incompatible version)",
        "dep_iq_missing": "Optional library imagequant is not installed ({exc})",
        "dep_iq_abi": "imagequant native dependency or API is incompatible ({exc})",
        "dep_resvg_import": "Cannot import resvg-py ({exc}). SVG watermark rendering requires this package.",
        "dep_resvg_not_callable": "resvg_py.svg_to_bytes is not callable. Please check your resvg-py version.",
        "dep_resvg_sig": "Incompatible resvg_py.svg_to_bytes signature: {sig}",
        "dep_resvg_abi": "Failed to render SVG with resvg-py (possible ABI or version mismatch): {exc}",
        "dep_resvg_render": "SVG watermark rendering failed: {exc}",
        "dep_wm_load_failed": "Failed to load watermark image: {exc}",
        # Config validation & persistence
        "cfg_save_failed": "Unable to save config file: {exc}",
        "cfg_must_dict": "Config field '{field}' must be a JSON object (dict).",
        "cfg_must_list": "Config field '{field}' must be a string array (list).",
        "cfg_list_item_str": "Config field '{field}[{idx}]' must be a string, got {typ}.",
        "cfg_must_int": "Config field '{field}' must be an integer, got {val!r}.",
        "cfg_int_range": "Config field '{field}' is out of range [{min_val}, {max_val}], got {val}.",
        "cfg_must_num": "Config field '{field}' must be a number, got {val!r}.",
        "cfg_must_finite": "Config field '{field}' must be a finite number, got {val!r}.",
        "cfg_float_range": "Config field '{field}' is out of range [{min_val}, {max_val}], got {val}.",
        "cfg_must_str_enum": "Config field '{field}' must be a string. Allowed values: {allowed}.",
        "cfg_invalid_enum": "Config field '{field}' has invalid value '{val}'. Allowed values: {allowed}.",
        "cfg_webp_unsupported": "Current Pillow build does not support WebP; cannot output WebP format.",
        "cfg_json_syntax": "Config file JSON syntax error: {exc}",
        "cfg_read_failed": "Unable to read config file: {exc}",
        "cfg_invalid_root": "Config file is empty or invalid; expected a JSON object.",
        "cfg_target_empty": "Config field 'process.target_formats' cannot be empty.",
        "cfg_target_unsupported": "Config field 'process.target_formats' contains unsupported format '{fmt}'. Allowed values: {allowed}.",
        "cfg_wm_filename_empty": "Config field 'watermark.image_filename' must be a non-empty string.",
        "cfg_wm_not_found": "Watermark image not found: {path}\nPlease make sure the file exists and the path is correct.",
        "cfg_default_created": "Config file not found. A default JSON config has been created in Sigil plugins_prefs:\n{path}\nPlease review the watermark image and filter rules in Settings and save.",
        # Image processing warnings & skip reasons
        "warn_no_imagecms": "Pillow ImageCms is unavailable; ICC profile cannot be verified or converted and was stripped (color profile not preserved)",
        "warn_icc_parse": "Embedded ICC color profile could not be parsed and was stripped (color profile not preserved)",
        "warn_icc_convert": "Failed to convert ICC profile ({space}) to sRGB ({exc}); stripped (color profile not preserved)",
        "warn_icc_mismatch": "ICC color space ({space}) does not match image mode ({mode}) and RGB output; stripped (color profile not preserved)",
        "skip_animated": "Multi-frame animated image ({frames} frames); skipped to prevent frame loss",
        "err_no_webp_encoder": "Current Pillow build does not include a WebP encoder; cannot save WebP image.",
        # Config editor dialog
        "cfg_dlg_title": "⚙️ Watermarker-Air Settings",
        "tab_basic": "General & Output",
        "lbl_threads": "Worker threads (1–32):",
        "lbl_output_fmt": "Output format:",
        "lbl_output_fmt_hint": "keep = preserve original format; other formats atomically sync the OPF manifest and XHTML/SVG/CSS references",
        "lbl_quality": "Output quality (1–100):",
        "lbl_target_fmts": "Target formats:",
        "tab_watermark": "Watermark Style",
        "lbl_wm_path": "Watermark image:",
        "btn_browse": "Browse...",
        "lbl_wm_width": "Watermark width:",
        "lbl_x_margin": "Horizontal margin (X):",
        "lbl_y_margin": "Vertical margin (Y):",
        "lbl_opacity": "Opacity (0.0–1.0):",
        "lbl_rotation": "Rotation (-360–360):",
        "tab_filter": "Exclusion Filters",
        "lbl_filter_hint": "Separate multiple entries with commas or newlines:",
        "lbl_ex_html": "Exclude chapters (exclude_html):",
        "lbl_ex_imgs": "Exclude images (exclude_images):",
        "lbl_ex_cls": "Exclude classes (exclude_classes):",
        "lbl_ex_tags": "Exclude tags (exclude_tags):",
        "btn_open_json": "📄 Edit JSON Externally",
        "btn_save_apply": "💾 Save & Apply",
        "btn_cancel": "Cancel",
        "dlg_select_wm": "Select Watermark Image",
        "ft_supported_wm": "Supported Watermark Images",
        "ft_all_files": "All Files",
        "title_error": "Error",
        "err_open_cfg": "Unable to open config file: {exc}",
        "err_no_target_fmt": "Please select at least one target image format!",
        "err_empty_wm_path": "Watermark image path cannot be empty!",
        "dep_resvg_title": "⚠️ Missing SVG Watermark Dependency",
        "dep_resvg_headline_selected": "An SVG watermark is selected, but resvg-py is not installed or failed to load.",
        "dep_resvg_headline_config": "The current config uses an SVG watermark, but resvg-py is not installed or failed to load.",
        "title_invalid_cfg": "Invalid Configuration",
        "title_saved": "Saved",
        "msg_saved": "Settings have been saved to Sigil plugins_prefs and applied!",
        # Main window
        "lbl_select_chapters": "📚 Select HTML Chapters to Scan",
        "lbl_select_chapters_hint": "Hold Ctrl or Shift to select multiple chapters (Ctrl+A to select all)",
        "col_id": "Manifest ID",
        "col_href": "File Path (Href)",
        "btn_open_config": "⚙️ Settings",
        "btn_scan_process": "🚀 Scan & Process",
        "btn_confirm_run": "✅ Confirm & Run",
        "btn_processing": "⏳ Processing...",
        "btn_no_images": "🚫 No Images",
        "btn_unavailable": "🚫 Unavailable",
        "chk_secondary_confirm": "🔍 Confirm Images",
        "title_in_progress": "Processing in Progress",
        "msg_confirm_close": "Watermarking is still in progress. Closing the window now will abort the task and discard all changes from this session.\n\nAre you sure you want to abort and exit?",
        "reason_no_images": "No images detected in this EPUB; processing is disabled (you can still open Settings)",
        "reason_no_chapters": "No HTML chapters detected in this EPUB; processing is disabled (you can still open Settings)",
        "reason_wm_not_ready_default": "Watermark image or settings not ready",
        "reason_wm_not_ready": "Settings/watermark not ready ({brief}); click Settings on the left to fix",
        "status_ready_prefix": "{prefix} (Output format: {fmt})",
        "status_ready": "Ready (Output format: {fmt})",
        "prefix_cfg_reloaded": "Settings updated and applied",
        "err_empty_bytes": "Read empty byte data",
        "err_read_img": "Failed to read image {uid}: {exc}",
        "status_processing": "Processing & staging: {done} / {total}",
        "err_stage_img": "Failed to stage image {uid}: {exc}",
        "log_skip_animated": "Skipped animated image {name}: {reason}",
        "err_render_img": "Failed to render image {uid}: {exc}",
        "status_aborted": "Aborted (EPUB unchanged)",
        "title_aborted": "Processing Aborted",
        "msg_aborted": "{count} image(s) failed to process. To protect EPUB integrity, this batch was not written:\n\n{details}",
        "status_committing": "Atomically committing changes and verifying EPUB manifest & references...",
        "msg_commit_failed": "A critical error occurred while committing changes. Closing this window will discard all changes in Sigil to protect the original EPUB:\n\n{exc}",
        "status_commit_failed": "Commit failed; closing window will discard changes",
        "title_commit_failed": "Commit Failed (Auto-Rollback Protected)",
        "status_done": "Completed",
        "summary_converted": "🔄 Cross-format converted & OPF synced: {count} ({xhtml} XHTML/SVG, {css} CSS updated)",
        "summary_animated": "🎞️ Skipped animated images (frame-safe): {count}",
        "summary_color_warn": "🎨 Color profile not preserved (mismatched ICC stripped): {count}",
        "title_done": "Completed",
        "msg_done": "Batch watermarking completed!\n\n✅ Watermarked: {success}\n🛑 Skipped or filtered: {skipped}{extra}\n\nSee the Sigil plugin console for the full list.",
        "title_finished": "Finished",
        "msg_no_matching_images": "No eligible images were found in the selected chapters, or all images were excluded by filter rules.",
        "reason_iq_missing_short": "imagequant is not installed",
        "dep_iq_title": "ℹ️ Optional Compression Notice",
        "dep_iq_headline": "No usable imagequant found. PNG images will fall back to standard Pillow lossless compression.",
        "status_preflight": "Running fail-closed preflight check...",
        "status_preflight_failed": "Preflight failed (EPUB unchanged)",
        "title_preflight_failed": "Preflight Check Failed",
        "msg_preflight_failed": "To prevent broken references during format conversion, processing was aborted:\n\n{exc}",
        # Console report
        "report_header": "[Watermark Processing Report]",
        "report_success": "\n✅ Watermarked files ({count}):",
        "report_none": "  (None)",
        "report_converted": "\n🔄 Format conversions & manifest sync ({count}):",
        "report_synced_refs": "  - Synced references: {xhtml} XHTML/SVG, {css} CSS",
        "report_cover_updated": ", OPF cover metadata updated",
        "report_animated": "\n🎞️ Skipped animated images (frame-safe, {count}):",
        "report_color_warn": "\n🎨 Color profile not preserved ({count}):",
        "report_skipped": "\n🛑 Filtered/skipped files ({count}):",
        "report_anim_suffix": " [Animated skipped: {note}]",
        # Chapter scan & Phase 2
        "err_chapter_empty": "Chapter '{name}' returned empty data",
        "status_scan_failed": "Chapter scan failed; UI restored",
        "title_scan_failed": "Scan Failed",
        "msg_scan_failed": "An error occurred while scanning the selected HTML chapters. The EPUB was not modified:\n\n{exc}",
        "status_scanning": "Scanning chapters: {done} / {total}",
        "log_scan_failed": "Chapter scan failed: {exc}",
        "title_phase2_suffix": " - Confirm Targets",
        "lbl_phase2_title": "🎯 Review and Confirm Target Images",
        "lbl_phase2_hint": "Images passing the exclusion filters are pre-selected; adjust selection as needed",
        "status_phase2": "Found {total} image(s); {selected} pre-selected for processing",
        "title_notice": "Notice",
        "msg_select_chapter_first": "Please select at least one chapter to scan!",
        "msg_select_image_first": "No images selected. Please select images or close the window!",
        # Dependency guide & entry point
        "dep_title_default": "⚠️ Plugin Environment Error",
        "dep_headline_default": "Required core component is missing; the plugin cannot start.",
        "dep_reason_blocking": "Reason",
        "dep_reason_fallback": "Fallback reason",
        "dep_hint_blocking": "Restart this plugin after installation completes.",
        "dep_hint_fallback": "You may click the button below to continue with fallback compression, or install it later for smaller PNG files.",
        "dep_info_body": "{reason_prefix}: {err_msg}\n\nPress Win+R and open [cmd] (or Terminal on macOS),\nthen copy and run the command below to install the package into the plugin directory:\n{extra_hint}",
        "title_copied": "Copied",
        "msg_copied": "Command copied to clipboard!\n\nPaste and run it in your terminal, then restart this plugin once installation finishes.",
        "btn_copy_cmd": "📋 Copy Install Command",
        "btn_continue_fallback": "Continue with Fallback",
        "btn_close": "Close",
        "log_resvg_missing": "[Missing SVG Renderer] {exc}",
        "log_config_guide": "[Configuration Guide] {exc}",
        "msg_run_in_sigil": "Please run this plugin inside Sigil.",
    },
}


def detect_ui_language(bk: Any = None) -> str:
    """按 Sigil 插件开发标准检测界面语言（优先读取 bk.sigil_ui_lang，兼容旧版与系统区域）。"""
    raw_lang: Optional[str] = None
    if bk is not None:
        try:
            lang_attr = getattr(bk, "sigil_ui_lang", None)
            if callable(lang_attr):
                lang_attr = lang_attr()
            if isinstance(lang_attr, str) and lang_attr.strip():
                raw_lang = lang_attr.strip()
        except Exception:
            pass

        if not raw_lang:
            try:
                wrapper = getattr(bk, "_w", None)
                w_lang = getattr(wrapper, "sigil_ui_lang", None)
                if isinstance(w_lang, str) and w_lang.strip():
                    raw_lang = w_lang.strip()
            except Exception:
                pass

    if not raw_lang:
        for env_key in ("LC_ALL", "LC_MESSAGES", "LANG"):
            env_val = os.environ.get(env_key, "").strip()
            if env_val:
                raw_lang = env_val.split(".", 1)[0]
                break

    if not raw_lang:
        try:
            loc = locale.getlocale()[0]
            if loc:
                raw_lang = str(loc)
        except Exception:
            pass

    norm = (raw_lang or "en").strip().lower().replace("-", "_")
    return "zh" if norm.startswith("zh") else "en"


def set_ui_language(lang: str) -> str:
    """设置当前插件 UI 语言（支持 zh / en，未知语言自动回退 en）。"""
    global _UI_LANG
    norm = (lang or "en").strip().lower().replace("-", "_")
    _UI_LANG = "zh" if norm.startswith("zh") else "en"
    return _UI_LANG


def get_ui_language() -> str:
    """获取当前生效的插件 UI 语言代码。"""
    return _UI_LANG


def tr(key: str, **kwargs: Any) -> str:
    """根据当前 UI 语言获取本地化文案。"""
    table = _TRANSLATIONS.get(_UI_LANG, _TRANSLATIONS["en"])
    template = table.get(key) or _TRANSLATIONS["en"].get(key) or key
    return template.format(**kwargs) if kwargs else template


set_ui_language(detect_ui_language(None))


# ==========================================
# 2. 路径规范化、编解码与词法级引用重写工具
# ==========================================
def normalize_href_basename(href: str) -> str:
    """提取路径/URL 中的规范化小写文件名（自动去除 query/fragment 并做 URL 解码）。"""
    clean = href.split("#", 1)[0].split("?", 1)[0]
    basename = clean.rsplit("/", 1)[-1]
    return unquote(basename).lower()


def extract_extension(href: str) -> str:
    """提取路径/URL 的小写扩展名（不含点号），无扩展名时返回空字符串。"""
    basename = normalize_href_basename(href)
    if "." not in basename:
        return ""
    return basename.rsplit(".", 1)[-1]


def get_image_mime(filename_or_ext: Optional[str], default: Optional[str] = None) -> Optional[str]:
    """根据扩展名推断 EPUB / W3C 标准 MIME 类型。"""
    if not filename_or_ext:
        return default
    ext = posixpath.splitext(filename_or_ext)[1].lower().lstrip(".")
    if ext in _MIME_MAP:
        return _MIME_MAP[ext]
    if ext:
        guessed, _ = mimetypes.guess_type(f"file.{ext}")
        if guessed and guessed.startswith("image/"):
            return guessed
    return default


def normalize_image_mime(mime_str: Optional[str]) -> str:
    """归一化图片 MIME（兼容非标准 image/jpg）。"""
    m = (mime_str or "").strip().lower()
    return "image/jpeg" if m == "image/jpg" else m


def get_platform_fonts() -> Tuple[str, str]:
    """返回当前平台适配的 (UI字体, 等宽字体)。"""
    if sys.platform == "win32":
        return ("微软雅黑" if _UI_LANG == "zh" else "Segoe UI"), "Consolas"
    if sys.platform == "darwin":
        return "Helvetica Neue", "Menlo"
    return "sans-serif", "monospace"


def _parse_version(version_str: Any) -> Tuple[int, ...]:
    match = re.search(r"^(\d+(?:\.\d+){1,2})", str(version_str))
    return tuple(int(p) for p in match.group(1).split(".")) if match else (0, 0, 0)


def open_file_externally(file_path: Path) -> None:
    """使用系统默认程序打开指定文件。"""
    if sys.platform == "win32":
        os.startfile(file_path)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(file_path)])
    else:
        subprocess.Popen(["xdg-open", str(file_path)])


def split_url_suffix(url_str: str) -> Tuple[str, str]:
    """拆分 URL 路径与 Query / Hash 后缀。"""
    q_idx = url_str.find("?")
    h_idx = url_str.find("#")
    if q_idx != -1 and h_idx != -1:
        split_idx = min(q_idx, h_idx)
    elif q_idx != -1:
        split_idx = q_idx
    elif h_idx != -1:
        split_idx = h_idx
    else:
        return url_str, ""
    return url_str[:split_idx], url_str[split_idx:]


def canonical_epub_path(href: Optional[str]) -> str:
    """统一 EPUB 容器路径归一化，清理首部斜杠与冗余相对段。"""
    if not href:
        return ""
    unescaped = html.unescape(href)
    unquoted = unquote(unescaped).replace("\\", "/").strip()
    norm = posixpath.normpath(unquoted).lstrip("/")
    return "" if norm == "." else norm


def _decode_css_escapes(text: str) -> str:
    """按 CSS Syntax Level 3 规范解码反斜杠转义与十六进制转义。"""
    if not text or "\\" not in text:
        return text

    def _repl(match: re.Match) -> str:
        if match.group("newline") is not None:
            return ""
        char_part = match.group("char")
        if char_part is not None:
            return char_part
        hex_part = match.group("hex")
        if hex_part is not None:
            cp = int(hex_part, 16)
            if cp == 0 or cp > 0x10FFFF or (0xD800 <= cp <= 0xDFFF):
                return "\ufffd"
            return chr(cp)
        return match.group(0)

    return _RE_CSS_ESCAPE.sub(_repl, text)


def normalize_epub_path(
    base_file_href: str, rel_url: str, is_css: bool = False
) -> Tuple[str, str]:
    """根据基准文件路径解析相对或根绝对路径，返回 (规范化容器路径, query/hash 后缀)。"""
    if not rel_url:
        return "", ""

    unescaped_url = html.unescape(rel_url)
    if is_css and "\\" in unescaped_url:
        unescaped_url = _decode_css_escapes(unescaped_url)
    clean_url, extra_suffix = split_url_suffix(unescaped_url)
    unquoted = unquote(clean_url).replace("\\", "/").strip()

    if not unquoted or unquoted.lower().startswith(
        ("data:", "http:", "https:", "mailto:", "javascript:", "ftp:", "#")
    ):
        return "", ""

    if unquoted.startswith("/"):
        norm_path = posixpath.normpath(unquoted.lstrip("/")).lstrip("/")
        while norm_path.startswith("../"):
            norm_path = norm_path[3:]
        norm_path = posixpath.normpath(norm_path).lstrip("/")
    elif base_file_href:
        base_dir = posixpath.dirname(canonical_epub_path(base_file_href))
        norm_path = posixpath.normpath(posixpath.join(base_dir, unquoted)).lstrip("/")
    else:
        norm_path = posixpath.normpath(unquoted).lstrip("/")

    if norm_path == ".":
        norm_path = ""
    return norm_path, extra_suffix


def get_relative_epub_path(from_file_href: str, target_book_path: str) -> str:
    """计算从 from_file_href 到 target_book_path 的 POSIX 相对路径。"""
    from_dir = posixpath.dirname(canonical_epub_path(from_file_href))
    target_norm = canonical_epub_path(target_book_path)
    try:
        rel = posixpath.relpath(target_norm, from_dir)
    except Exception:
        rel = target_norm
    return rel.replace("\\", "/")


def safe_decode_text(data: Any, strict: bool = False) -> Tuple[str, bool]:
    """安全解码 XML/SVG/HTML/CSS 文本（支持 UTF-16/UTF-8 BOM、XML encoding 与 CSS @charset）。"""
    if isinstance(data, str):
        return data, False
    if not isinstance(data, bytes):
        return str(data), False

    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        try:
            return data.decode("utf-16"), True
        except UnicodeDecodeError as exc:
            if strict:
                raise UnicodeDecodeError(
                    exc.encoding, exc.object, exc.start, exc.end,
                    f"UTF-16 文本解码失败: {exc.reason}",
                ) from exc

    if data.startswith(b"\xef\xbb\xbf"):
        try:
            return data.decode("utf-8-sig"), True
        except UnicodeDecodeError as exc:
            if strict:
                raise UnicodeDecodeError(
                    exc.encoding, exc.object, exc.start, exc.end,
                    f"UTF-8 BOM 文本解码失败: {exc.reason}",
                ) from exc

    match = _RE_XML_ENC_BYTES.search(data) or _RE_CSS_CHARSET_BYTES.search(data)
    if match:
        enc = match.group(1).decode("ascii", errors="ignore").strip()
        if enc:
            try:
                return data.decode(enc), True
            except (UnicodeDecodeError, LookupError):
                pass

    try:
        return data.decode("utf-8"), True
    except UnicodeDecodeError as exc:
        if strict:
            raise ValueError(
                f"无法按声明编码或 UTF-8 无损解码文本文件，已中止改写以防内容损坏: {exc}"
            ) from exc
        return data.decode("utf-8", errors="replace"), True


def update_xml_encoding_header(text: str, new_enc: str = "utf-8") -> str:
    """更新 XML 头部的 encoding 声明。"""
    return _RE_XML_ENC_STR.sub(rf"\g<1>{new_enc}\g<3>", text, count=1)


def update_css_charset_header(text: str, new_enc: str = "utf-8") -> str:
    """更新 CSS 头部的 @charset 声明。"""
    return _RE_CSS_CHARSET_STR.sub(rf"\g<1>{new_enc}\g<3>", text, count=1)


def iter_tag_attributes(tag_text: str) -> Iterable[Tuple[str, str, Optional[str], int, int]]:
    """按 HTML/XML 词法顺序扫描标签真实属性，跳过属性值内部文本。"""
    m_open = _RE_TAG_OPEN.match(tag_text)
    if not m_open:
        return
    pos = m_open.end()
    n = len(tag_text)
    while pos < n:
        if _RE_TAG_CLOSE.match(tag_text[pos:]):
            break
        m = _RE_TAG_ATTR_NEXT.match(tag_text, pos)
        if not m or m.end() == pos:
            pos += 1
            continue
        attr_name = m.group(2)
        eq = m.group(3)
        quote_ch = m.group(4)
        if eq is not None:
            if quote_ch is not None:
                val = m.group(5) if m.group(5) is not None else ""
                val_start, val_end = m.span(5)
            else:
                val = m.group(6) if m.group(6) is not None else ""
                val_start, val_end = m.span(6)
            yield attr_name, val, quote_ch, val_start, val_end
        pos = m.end()


def rewrite_tag_attributes(
    tag_text: str, transform_fn: Callable[[str, str, Optional[str]], str]
) -> str:
    """基于精确位置切片重写标签真实属性值，完整保留原有引号、空格与顺序。"""
    edits: List[Tuple[int, int, str]] = []
    for attr_name, orig_val, quote_ch, val_start, val_end in iter_tag_attributes(tag_text):
        new_val = transform_fn(attr_name, orig_val, quote_ch)
        if new_val != orig_val and val_start >= 0 and val_end >= val_start:
            edits.append((val_start, val_end, new_val))
    if not edits:
        return tag_text
    out: List[str] = []
    last = 0
    for start, end, repl in edits:
        out.append(tag_text[last:start])
        out.append(repl)
        last = end
    out.append(tag_text[last:])
    return "".join(out)


def parse_srcset_candidates(srcset_val: str) -> List[Tuple[str, str]]:
    """按 HTML5 srcset 语法解析候选项列表，返回 [(url, descriptor), ...]。"""
    candidates: List[Tuple[str, str]] = []
    if not srcset_val:
        return candidates

    n = len(srcset_val)
    i = 0
    while i < n:
        while i < n and (srcset_val[i].isspace() or srcset_val[i] == ","):
            i += 1
        if i >= n:
            break

        url_start = i
        while i < n and not srcset_val[i].isspace():
            i += 1
        url_token = srcset_val[url_start:i]

        if url_token.endswith(","):
            clean_url = url_token.rstrip(",")
            if clean_url:
                if "," in clean_url and not clean_url.lower().startswith("data:"):
                    for part in clean_url.split(","):
                        part = part.strip()
                        if part:
                            candidates.append((part, ""))
                else:
                    candidates.append((clean_url, ""))
            continue

        while i < n and srcset_val[i].isspace():
            i += 1

        desc_start = i
        in_parens = 0
        while i < n:
            ch = srcset_val[i]
            if ch == "(":
                in_parens += 1
            elif ch == ")" and in_parens > 0:
                in_parens -= 1
            elif ch == "," and in_parens == 0:
                break
            i += 1

        descriptor = srcset_val[desc_start:i].strip()
        if i < n and srcset_val[i] == ",":
            i += 1

        if descriptor:
            candidates.append((url_token, descriptor))
        elif "," in url_token and not url_token.lower().startswith("data:"):
            for part in url_token.split(","):
                part = part.strip()
                if part:
                    candidates.append((part, ""))
        else:
            candidates.append((url_token, ""))

    return candidates


def _is_css_ident_char(ch: str) -> bool:
    return ch.isalnum() or ch in ("_", "-") or ord(ch) > 127


def _is_css_non_printable(ch: str) -> bool:
    cp = ord(ch)
    return (0x00 <= cp <= 0x08) or cp == 0x0B or (0x0E <= cp <= 0x1F) or cp == 0x7F


def _consume_bad_url_remnants(css_text: str, pos: int) -> int:
    n = len(css_text)
    k = pos
    while k < n:
        c = css_text[k]
        if c == ")":
            return k + 1
        if c == "\\" and k + 1 < n and css_text[k + 1] not in ("\n", "\r", "\f"):
            k += 2
            continue
        k += 1
    return n


def _match_quote_token(
    text: str, pos: int, allow_xml_entities: bool = False
) -> Tuple[Optional[str], Optional[str]]:
    if pos >= len(text):
        return None, None
    ch = text[pos]
    if ch == '"':
        return '"', "d"
    if ch == "'":
        return "'", "s"
    if allow_xml_entities and ch == "&":
        m = _RE_XML_QUOTE_ENTITY.match(text, pos)
        if m:
            tok = m.group(0)
            low = tok.lower()
            kind = "d" if low in ("&quot;", "&#34;", "&#x22;") else "s"
            return tok, kind
    return None, None


def _scan_css_urls(
    css_text: str, allow_xml_entities: bool = False
) -> List[Tuple[int, int, str, Optional[str]]]:
    """CSS Syntax Level 3 词法状态机：跳过注释与普通字符串，精确扫描真实 url(...) 参数。"""
    matches: List[Tuple[int, int, str, Optional[str]]] = []
    if not css_text:
        return matches

    n = len(css_text)
    i = 0
    while i < n:
        ch = css_text[i]

        # 1. CSS 注释 /* ... */
        if ch == "/" and i + 1 < n and css_text[i + 1] == "*":
            end = css_text.find("*/", i + 2)
            i = n if end == -1 else end + 2
            continue

        # 2. url(...) 函数（要求位于标识符边界）
        if ch in ("u", "U") and i + 3 <= n and css_text[i : i + 3].lower() == "url":
            prev_ok = (i == 0) or (not _is_css_ident_char(css_text[i - 1]))
            if prev_ok:
                j = i + 3
                if j < n and css_text[j] == "(":
                    j += 1
                    while j < n and css_text[j] in _CSS_WHITESPACE:
                        j += 1
                    q_tok, q_kind = _match_quote_token(
                        css_text, j, allow_xml_entities=allow_xml_entities
                    )
                    if q_tok is not None:
                        val_start = j + len(q_tok)
                        k = val_start
                        end_tok = None
                        while k < n:
                            c = css_text[k]
                            if c == "\\" and k + 1 < n:
                                if (
                                    css_text[k + 1] == "\r"
                                    and k + 2 < n
                                    and css_text[k + 2] == "\n"
                                ):
                                    k += 3
                                else:
                                    k += 2
                                continue
                            if c in ("\n", "\r", "\f"):
                                break
                            cand_tok, cand_kind = _match_quote_token(
                                css_text, k, allow_xml_entities=allow_xml_entities
                            )
                            if cand_tok is not None and cand_kind == q_kind:
                                end_tok = cand_tok
                                break
                            k += 1
                        if end_tok is not None:
                            val_end = k
                            m_close = k + len(end_tok)
                            while m_close < n and css_text[m_close] in _CSS_WHITESPACE:
                                m_close += 1
                            if m_close < n and css_text[m_close] == ")":
                                matches.append(
                                    (val_start, val_end, css_text[val_start:val_end], q_tok)
                                )
                                i = m_close + 1
                                continue
                            i = m_close
                            continue
                        i = k
                        continue
                    else:
                        val_start = j
                        k = j
                        val_end = None
                        invalid = False
                        while k < n:
                            c = css_text[k]
                            if c == "\\":
                                if k + 1 >= n or css_text[k + 1] in ("\n", "\r", "\f"):
                                    invalid = True
                                    break
                                if css_text[k + 1] in _HEX_DIGITS:
                                    k += 1
                                    hex_count = 0
                                    while k < n and hex_count < 6 and css_text[k] in _HEX_DIGITS:
                                        k += 1
                                        hex_count += 1
                                    if k + 1 < n and css_text[k] == "\r" and css_text[k + 1] == "\n":
                                        k += 2
                                    elif k < n and css_text[k] in _CSS_WHITESPACE:
                                        k += 1
                                else:
                                    k += 2
                                continue
                            if c == ")":
                                val_end = k
                                break
                            if c in _CSS_WHITESPACE:
                                val_end = k
                                while k < n and css_text[k] in _CSS_WHITESPACE:
                                    k += 1
                                if k >= n or css_text[k] != ")":
                                    invalid = True
                                break
                            if c in ('"', "'", "(") or _is_css_non_printable(c):
                                invalid = True
                                break
                            k += 1
                        if not invalid and val_end is not None and k < n and css_text[k] == ")":
                            if val_end > val_start:
                                matches.append(
                                    (val_start, val_end, css_text[val_start:val_end], None)
                                )
                            i = k + 1
                            continue
                        i = _consume_bad_url_remnants(css_text, k)
                        continue

        # 3. 位于 url(...) 之外的普通 CSS 字符串字面量
        str_tok, str_kind = _match_quote_token(
            css_text, i, allow_xml_entities=allow_xml_entities
        )
        if str_tok is not None:
            i += len(str_tok)
            while i < n:
                c = css_text[i]
                if c == "\\" and i + 1 < n:
                    if css_text[i + 1] == "\r" and i + 2 < n and css_text[i + 2] == "\n":
                        i += 3
                    else:
                        i += 2
                    continue
                if c in ("\n", "\r", "\f"):
                    break
                cand_tok, cand_kind = _match_quote_token(
                    css_text, i, allow_xml_entities=allow_xml_entities
                )
                if cand_tok is not None and cand_kind == str_kind:
                    i += len(cand_tok)
                    break
                i += 1
            continue

        i += 1

    return matches


def rewrite_css_urls(
    css_text: str,
    url_resolver: Callable[[str], str],
    allow_xml_entities: bool = False,
) -> str:
    """通过 CSS 词法状态机重写真实 url(...) 地址，保留注释、普通字符串与原有引号格式。"""
    scanned = _scan_css_urls(css_text, allow_xml_entities=allow_xml_entities)
    if not scanned:
        return css_text
    edits: List[Tuple[int, int, str]] = []
    for val_start, val_end, raw_url, _quote_tok in scanned:
        new_url = url_resolver(raw_url)
        if new_url != raw_url:
            if allow_xml_entities and "&" in new_url and "&amp;" not in new_url:
                new_url = new_url.replace("&", "&amp;")
            edits.append((val_start, val_end, new_url))
    if not edits:
        return css_text
    out: List[str] = []
    last = 0
    for start, end, repl in edits:
        out.append(css_text[last:start])
        out.append(repl)
        last = end
    out.append(css_text[last:])
    return "".join(out)


# ==========================================
# 3. 依赖检查、按需探测与 Sigil plugins_prefs 路径解析
# ==========================================
class ConfigError(RuntimeError):
    """配置文件缺失或配置项非法。"""


class ResvgDependencyError(RuntimeError):
    """按需渲染 SVG 水印时 resvg-py 缺失或 ABI/接口不兼容。"""


class AnimatedImageSkipped(RuntimeError):
    """检测到多帧动画图片，主动跳过以防丢帧。"""


def resolve_sigil_prefs_json_path(bk: Any = None) -> Path:
    """解析 Sigil 官方 plugins_prefs 下的插件 JSON 配置文件路径（优先读取 JSONPrefs.file_path）。"""
    if bk is not None and hasattr(bk, "getPrefs"):
        try:
            prefs_obj = bk.getPrefs()
            for attr in ("file_path", "json_path", "path", "prefs_path"):
                candidate = getattr(prefs_obj, attr, None)
                if candidate:
                    return Path(str(candidate))
        except Exception:
            pass

    wrapper = getattr(bk, "_w", None) if bk is not None else None
    plugin_name = getattr(wrapper, "plugin_name", None) or _PLUGIN_DIR.name

    prefs_dir = getattr(wrapper, "prefs_dir", None)
    if prefs_dir:
        return Path(str(prefs_dir)) / "plugins_prefs" / plugin_name / f"{plugin_name}.json"

    if _PLUGIN_DIR.parent.name.lower() == "plugins":
        return _PLUGIN_DIR.parent.parent / "plugins_prefs" / plugin_name / f"{plugin_name}.json"

    return _PLUGIN_DIR / "plugins_prefs" / plugin_name / f"{plugin_name}.json"


def check_dependencies() -> Optional[str]:
    """检查核心必选依赖（Pillow）是否存在、版本达标且原生 ABI/编解码器正常。"""
    try:
        import PIL
        from PIL import Image, ImageOps, features

        if hasattr(PIL, "__version__") and _parse_version(PIL.__version__) < (8, 0):
            return tr("dep_pillow_low", ver=PIL.__version__)

        # 验证底层 C 扩展 (_imaging) 与核心基础操作 ABI 可用
        probe_img = Image.new("RGBA", (2, 2), (255, 0, 0, 255))
        try:
            transposed = ImageOps.exif_transpose(probe_img)
            if transposed is not probe_img:
                transposed.close()
        finally:
            probe_img.close()

        missing_codecs: List[str] = []
        if not features.check("jpg"):
            missing_codecs.append("JPEG")
        if not features.check("zlib"):
            missing_codecs.append("PNG/zlib")
        if missing_codecs:
            return tr("dep_pillow_codecs", codecs=", ".join(missing_codecs))

        return None
    except Exception as exc:
        return tr("dep_pillow_failed", exc=exc)


def probe_imagequant() -> Tuple[Optional[Any], Optional[str]]:
    """探测可选依赖 imagequant 及其底层原生库 ABI/接口是否可用。"""
    try:
        import imagequant
        from PIL import Image

        quant_fn = getattr(imagequant, "quantize_pil_image", None)
        if not callable(quant_fn):
            return None, tr("dep_iq_no_api")

        # 轻量级冒烟测试，验证原生动态库 ABI 与 Pillow 互操作正常
        probe = Image.new("RGBA", (2, 2), (128, 64, 32, 255))
        try:
            out = quant_fn(probe, max_quality=90)
            if hasattr(out, "close"):
                out.close()
        finally:
            probe.close()

        return imagequant, None
    except ImportError as exc:
        return None, tr("dep_iq_missing", exc=exc)
    except Exception as exc:
        return None, tr("dep_iq_abi", exc=exc)


def svg2img(svg_path: Path, svg_width: int) -> Any:
    """按需加载 resvg-py，将 SVG 文件按指定像素宽度栅格化为 RGBA Pillow Image。"""
    from PIL import Image, UnidentifiedImageError

    try:
        from resvg_py import svg_to_bytes
    except Exception as exc:
        raise ResvgDependencyError(
            tr("dep_resvg_import", exc=exc)
        ) from exc

    if not callable(svg_to_bytes):
        raise ResvgDependencyError(tr("dep_resvg_not_callable"))

    try:
        sig = inspect.signature(svg_to_bytes)
        params = sig.parameters
        has_var_kw = any(p.kind == inspect.Parameter.VAR_KEYWORD for p in params.values())
        if not has_var_kw and ("svg_path" not in params or "width" not in params):
            raise ResvgDependencyError(
                tr("dep_resvg_sig", sig=sig)
            )
    except ResvgDependencyError:
        raise
    except Exception:
        pass

    width = max(1, int(svg_width))
    try:
        raw_bytes = svg_to_bytes(svg_path=str(svg_path), width=width)
    except (OSError, TypeError, AttributeError, ImportError) as exc:
        raise ResvgDependencyError(
            tr("dep_resvg_abi", exc=exc)
        ) from exc
    except Exception as exc:
        raise RuntimeError(tr("dep_resvg_render", exc=exc)) from exc

    with BytesIO(raw_bytes) as svg_buffer:
        try:
            with Image.open(svg_buffer) as img:
                return img.convert("RGBA")
        except Exception as exc:
            raise UnidentifiedImageError(tr("dep_wm_load_failed", exc=exc)) from exc


# ==========================================
# 4. 配置模型、原子 JSON 持久化与核心水印处理引擎
# ==========================================
def _atomic_write_json(target_path: Path, data: Dict[str, Any]) -> None:
    """以“同目录临时文件 + fsync + os.replace”方式原子写入 JSON 配置。"""
    target_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path: Optional[str] = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            encoding="utf-8",
            dir=str(target_path.parent),
            prefix=f".{target_path.name}.",
            suffix=".tmp",
            delete=False,
        ) as fh:
            tmp_path = fh.name
            json.dump(data, fh, ensure_ascii=False, indent=2)
            fh.write("\n")
            fh.flush()
            try:
                os.fsync(fh.fileno())
            except OSError:
                pass
        os.replace(tmp_path, str(target_path))
        tmp_path = None
    except OSError as exc:
        raise PermissionError(tr("cfg_save_failed", exc=exc)) from exc
    finally:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


def _require_dict(obj: Any, field_name: str) -> Dict[str, Any]:
    if not isinstance(obj, dict):
        raise ConfigError(tr("cfg_must_dict", field=field_name))
    return obj


def _require_str_list(obj: Any, field_name: str) -> List[str]:
    if not isinstance(obj, list):
        raise ConfigError(tr("cfg_must_list", field=field_name))
    result: List[str] = []
    for idx, item in enumerate(obj):
        if not isinstance(item, str):
            raise ConfigError(
                tr("cfg_list_item_str", field=field_name, idx=idx, typ=type(item).__name__)
            )
        cleaned = item.strip()
        if cleaned:
            result.append(cleaned)
    return result


def _require_int(obj: Any, field_name: str, min_val: int, max_val: int) -> int:
    if isinstance(obj, bool) or not isinstance(obj, int):
        raise ConfigError(
            tr("cfg_must_int", field=field_name, val=obj)
        )
    if obj < min_val or obj > max_val:
        raise ConfigError(
            tr("cfg_int_range", field=field_name, min_val=min_val, max_val=max_val, val=obj)
        )
    return obj


def _require_float(obj: Any, field_name: str, min_val: float, max_val: float) -> float:
    if isinstance(obj, bool) or not isinstance(obj, (int, float)):
        raise ConfigError(
            tr("cfg_must_num", field=field_name, val=obj)
        )
    val = float(obj)
    if not math.isfinite(val):
        raise ConfigError(tr("cfg_must_finite", field=field_name, val=obj))
    if val < min_val or val > max_val:
        raise ConfigError(
            tr("cfg_float_range", field=field_name, min_val=min_val, max_val=max_val, val=val)
        )
    return val


def _require_enum(obj: Any, field_name: str, allowed: Set[str]) -> str:
    if not isinstance(obj, str):
        raise ConfigError(
            tr("cfg_must_str_enum", field=field_name, allowed=", ".join(sorted(allowed)))
        )
    val = obj.strip().lower()
    if val not in allowed:
        raise ConfigError(
            tr("cfg_invalid_enum", field=field_name, val=obj, allowed=", ".join(sorted(allowed)))
        )
    return val


@dataclass(frozen=True)
class WatermarkConfig:
    """结构化并经过严格类型/枚举/边界校验的水印插件配置。"""

    threads: int
    exclude_html_stems: Set[str]
    exclude_images: Set[str]
    exclude_classes: Set[str]
    exclude_tags: Set[str]
    target_formats: Set[str]
    output_format: str
    output_quality: int
    watermark_path: Path
    watermark_opacity: float
    watermark_rotation: float
    watermark_width: int
    watermark_width_is_percent: bool
    watermark_x_begin: str
    watermark_x_margin: int
    watermark_x_margin_is_percent: bool
    watermark_y_begin: str
    watermark_y_margin: int
    watermark_y_margin_is_percent: bool


class SigilWatermarker:
    """线程安全的 EPUB 图片批量水印引擎。"""

    DEFAULT_CONFIG: Dict[str, Any] = {
        "threads": 4,
        "filter": {
            "exclude_html": ["cover.xhtml", "nav.xhtml"],
            "exclude_images": ["logo.png"],
            "exclude_classes": ["no-watermark"],
            "exclude_tags": ["p"],
        },
        "process": {
            "target_formats": ["jpg", "jpeg", "png", "webp"],
            "output_format": "keep",
            "quality": 95,
        },
        "watermark": {
            "image_filename": "watermark.png",
            "width": {"unit_is_px_or_percent": "percent", "width_value": 10},
            "x_margin": {
                "begin_from_left_or_right": "right",
                "unit_is_px_or_percent": "percent",
                "margin_value": 5,
            },
            "y_margin": {
                "begin_from_top_or_bottom": "bottom",
                "unit_is_px_or_percent": "percent",
                "margin_value": 5,
            },
            "opacity": 0.5,
            "rotation": 0,
        },
    }

    _WM_CACHE_MAX_SIZE = 64

    def __init__(
        self,
        config_json_path: Path,
        max_epub_img_width: int = 1000,
        bk: Any = None,
    ) -> None:
        from PIL import Image, ImageOps, features

        self._Image = Image
        self._ImageOps = ImageOps
        self._pil_features = features
        self._ImageCms: Any = None
        self._srgb_profile: Any = None
        self._srgb_icc_bytes: Optional[bytes] = None
        try:
            from PIL import ImageCms

            self._ImageCms = ImageCms
            self._srgb_profile = ImageCms.createProfile("sRGB")
            self._srgb_icc_bytes = ImageCms.ImageCmsProfile(
                self._srgb_profile
            ).tobytes()
        except Exception:
            self._ImageCms = None
            self._srgb_profile = None
            self._srgb_icc_bytes = None
        self._imagequant: Any = None
        self.imagequant_unavailable_reason: Optional[str] = None
        self.cfg = self._load_config(config_json_path, bk=bk)

        if self.cfg.output_format == "webp" and not features.check("webp"):
            raise ConfigError(tr("cfg_webp_unsupported"))

        self.threads = self.cfg.threads
        self.exclude_html_stems = self.cfg.exclude_html_stems
        self.exclude_images = self.cfg.exclude_images
        self.exclude_classes = self.cfg.exclude_classes
        self.exclude_tags = self.cfg.exclude_tags
        self.target_formats = self.cfg.target_formats
        self.output_format = self.cfg.output_format
        self.output_quality = self.cfg.output_quality

        resampling = getattr(Image, "Resampling", Image)
        self.resample_filter = getattr(resampling, "LANCZOS", 1)
        # Pillow rotate/transform 不支持 LANCZOS，旋转统一使用高质量 BICUBIC
        self.rotate_filter = getattr(resampling, "BICUBIC", 3)

        if self.cfg.output_format in ("keep", "png") and self.cfg.output_quality < 100:
            iq_mod, iq_err = probe_imagequant()
            self._imagequant = iq_mod
            self.imagequant_unavailable_reason = iq_err

        self._wm_cache: Dict[int, Any] = OrderedDict()
        self._wm_cache_lock = threading.Lock()
        self._prepared_watermark = self._load_and_prepare_watermark(max_epub_img_width)

    def needs_imagequant_fallback(
        self, image_ids: Iterable[str], href_getter: Callable[[str], str]
    ) -> bool:
        """判断当前批次是否会实际落入 PNG 的 imagequant 降级压缩分支。"""
        if self._imagequant is not None or self.cfg.output_quality >= 100:
            return False
        if self.cfg.output_format == "png":
            return True
        if self.cfg.output_format == "keep":
            for uid in image_ids:
                if extract_extension(href_getter(uid)) == "png":
                    return True
        return False

    @classmethod
    def _sync_bk_prefs(cls, bk: Any, data: Dict[str, Any]) -> None:
        if bk is None or not hasattr(bk, "savePrefs"):
            return
        try:
            bk_prefs = bk.getPrefs() if hasattr(bk, "getPrefs") else None
            if isinstance(bk_prefs, dict):
                bk_prefs.clear()
                bk_prefs.update(copy.deepcopy(data))
                bk.savePrefs(bk_prefs)
            else:
                bk.savePrefs(copy.deepcopy(data))
        except Exception:
            pass

    @classmethod
    def ensure_default_config(cls, config_json_path: Path, bk: Any = None) -> bool:
        """若配置文件不存在则原子写入默认 JSON 配置，返回是否新建了文件。"""
        if config_json_path.exists():
            return False
        if bk is not None and hasattr(bk, "getPrefs"):
            try:
                existing = bk.getPrefs()
                if isinstance(existing, dict) and existing:
                    _atomic_write_json(config_json_path, dict(existing))
                    return False
            except Exception:
                pass
        default_copy = copy.deepcopy(cls.DEFAULT_CONFIG)
        _atomic_write_json(config_json_path, default_copy)
        cls._sync_bk_prefs(bk, default_copy)
        return True

    @classmethod
    def load_raw_config(cls, config_json_path: Path, bk: Any = None) -> Dict[str, Any]:
        """读取原始 JSON 配置字典，供配置加载与 GUI 编辑器复用。"""
        cls.ensure_default_config(config_json_path, bk=bk)
        try:
            with open(config_json_path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
        except json.JSONDecodeError as exc:
            raise ConfigError(tr("cfg_json_syntax", exc=exc)) from exc
        except OSError as exc:
            raise ConfigError(tr("cfg_read_failed", exc=exc)) from exc

        if not isinstance(data, dict):
            raise ConfigError(tr("cfg_invalid_root"))
        return data

    @classmethod
    def save_raw_config(
        cls, config_json_path: Path, data: Dict[str, Any], bk: Any = None
    ) -> None:
        """将配置字典以原子替换方式安全写入 JSON 文件并同步到 Sigil plugins_prefs。"""
        _atomic_write_json(config_json_path, data)
        cls._sync_bk_prefs(bk, data)

    @classmethod
    def validate_config_dict(cls, data: Any) -> WatermarkConfig:
        """对配置字典执行完整的类型、枚举和数值范围校验。"""
        root = _require_dict(data, "root")

        threads = _require_int(root.get("threads", 4), "threads", 1, 32)
        filter_data = _require_dict(root.get("filter", {}), "filter")
        process_data = _require_dict(root.get("process", {}), "process")
        wm_data = _require_dict(root.get("watermark", {}), "watermark")

        raw_ex_html = _require_str_list(
            filter_data.get("exclude_html", []), "filter.exclude_html"
        )
        raw_ex_imgs = _require_str_list(
            filter_data.get("exclude_images", []), "filter.exclude_images"
        )
        raw_ex_cls = _require_str_list(
            filter_data.get("exclude_classes", []), "filter.exclude_classes"
        )
        raw_ex_tags = _require_str_list(
            filter_data.get("exclude_tags", []), "filter.exclude_tags"
        )

        exclude_html_stems = {
            Path(normalize_href_basename(n)).stem for n in raw_ex_html if n
        }
        exclude_images = {normalize_href_basename(n) for n in raw_ex_imgs if n}
        exclude_classes = {c for c in raw_ex_cls if c}
        exclude_tags = {t.lower() for t in raw_ex_tags if t}

        raw_target_fmts = _require_str_list(
            process_data.get("target_formats", ["jpg", "jpeg", "png", "webp"]),
            "process.target_formats",
        )
        if not raw_target_fmts:
            raise ConfigError(tr("cfg_target_empty"))
        target_formats: Set[str] = set()
        for fmt in raw_target_fmts:
            norm = fmt.lower().lstrip(".")
            if norm not in _SUPPORTED_TARGET_FORMATS:
                raise ConfigError(
                    tr("cfg_target_unsupported", fmt=fmt, allowed=", ".join(sorted(_SUPPORTED_TARGET_FORMATS)))
                )
            target_formats.add(norm)

        output_format = _require_enum(
            process_data.get("output_format", "keep"),
            "process.output_format",
            _SUPPORTED_OUTPUT_FORMATS,
        )
        output_quality = _require_int(
            process_data.get("quality", 95), "process.quality", 1, 100
        )

        raw_wm_filename = wm_data.get("image_filename", "watermark.png")
        if not isinstance(raw_wm_filename, str) or not raw_wm_filename.strip():
            raise ConfigError(tr("cfg_wm_filename_empty"))
        wm_filename = raw_wm_filename.strip()
        wm_candidate = Path(wm_filename)
        watermark_path = (
            wm_candidate if wm_candidate.is_absolute() else (_PLUGIN_DIR / wm_candidate)
        )
        if not watermark_path.is_file():
            raise FileNotFoundError(
                tr("cfg_wm_not_found", path=watermark_path)
            )

        opacity = _require_float(wm_data.get("opacity", 0.5), "watermark.opacity", 0.0, 1.0)
        rotation = _require_float(
            wm_data.get("rotation", 0), "watermark.rotation", -360.0, 360.0
        )

        wm_width_data = _require_dict(wm_data.get("width", {}), "watermark.width")
        wm_width_unit = _require_enum(
            wm_width_data.get("unit_is_px_or_percent", "percent"),
            "watermark.width.unit_is_px_or_percent",
            _SUPPORTED_UNITS,
        )
        wm_width_is_percent = wm_width_unit == "percent"
        wm_width = _require_int(
            wm_width_data.get("width_value", 10),
            "watermark.width.width_value",
            1,
            100 if wm_width_is_percent else 10000,
        )

        wm_x_data = _require_dict(wm_data.get("x_margin", {}), "watermark.x_margin")
        wm_x_begin = _require_enum(
            wm_x_data.get("begin_from_left_or_right", "right"),
            "watermark.x_margin.begin_from_left_or_right",
            _SUPPORTED_X_ORIGINS,
        )
        wm_x_unit = _require_enum(
            wm_x_data.get("unit_is_px_or_percent", "percent"),
            "watermark.x_margin.unit_is_px_or_percent",
            _SUPPORTED_UNITS,
        )
        wm_x_is_percent = wm_x_unit == "percent"
        wm_x_margin = _require_int(
            wm_x_data.get("margin_value", 5),
            "watermark.x_margin.margin_value",
            0,
            100 if wm_x_is_percent else 10000,
        )

        wm_y_data = _require_dict(wm_data.get("y_margin", {}), "watermark.y_margin")
        wm_y_begin = _require_enum(
            wm_y_data.get("begin_from_top_or_bottom", "bottom"),
            "watermark.y_margin.begin_from_top_or_bottom",
            _SUPPORTED_Y_ORIGINS,
        )
        wm_y_unit = _require_enum(
            wm_y_data.get("unit_is_px_or_percent", "percent"),
            "watermark.y_margin.unit_is_px_or_percent",
            _SUPPORTED_UNITS,
        )
        wm_y_is_percent = wm_y_unit == "percent"
        wm_y_margin = _require_int(
            wm_y_data.get("margin_value", 5),
            "watermark.y_margin.margin_value",
            0,
            100 if wm_y_is_percent else 10000,
        )

        return WatermarkConfig(
            threads=threads,
            exclude_html_stems=exclude_html_stems,
            exclude_images=exclude_images,
            exclude_classes=exclude_classes,
            exclude_tags=exclude_tags,
            target_formats=target_formats,
            output_format=output_format,
            output_quality=output_quality,
            watermark_path=watermark_path,
            watermark_opacity=opacity,
            watermark_rotation=rotation,
            watermark_width=wm_width,
            watermark_width_is_percent=wm_width_is_percent,
            watermark_x_begin=wm_x_begin,
            watermark_x_margin=wm_x_margin,
            watermark_x_margin_is_percent=wm_x_is_percent,
            watermark_y_begin=wm_y_begin,
            watermark_y_margin=wm_y_margin,
            watermark_y_margin_is_percent=wm_y_is_percent,
        )

    @classmethod
    def _load_config(cls, config_json_path: Path, bk: Any = None) -> WatermarkConfig:
        if cls.ensure_default_config(config_json_path, bk=bk):
            raise ConfigError(
                tr("cfg_default_created", path=config_json_path)
            )

        data = cls.load_raw_config(config_json_path, bk=bk)
        return cls.validate_config_dict(data)

    def _load_and_prepare_watermark(self, max_epub_img_width: int) -> Any:
        cfg = self.cfg
        if cfg.watermark_path.suffix.lower() == ".svg":
            render_width = (
                cfg.watermark_width
                if (not cfg.watermark_width_is_percent and cfg.watermark_rotation == 0)
                else max(max_epub_img_width, 1000)
            )
            wm = svg2img(cfg.watermark_path, render_width)
        else:
            with self._Image.open(cfg.watermark_path) as raw_img:
                transposed = self._ImageOps.exif_transpose(raw_img)
                try:
                    wm = transposed.convert("RGBA")
                finally:
                    if transposed is not raw_img:
                        transposed.close()

        if cfg.watermark_opacity < 1.0:
            alpha = wm.getchannel("A")
            lut = [int(i * cfg.watermark_opacity) for i in range(256)]
            wm.putalpha(alpha.point(lut))

        if cfg.watermark_rotation != 0:
            wm = wm.rotate(
                cfg.watermark_rotation, expand=True, resample=self.rotate_filter
            )

        if not cfg.watermark_width_is_percent and wm.width != cfg.watermark_width:
            tw = max(1, cfg.watermark_width)
            th = max(1, tw * wm.height // wm.width)
            wm = wm.resize((tw, th), resample=self.resample_filter)

        wm.load()
        return wm

    def _get_scaled_watermark(self, image_width: int) -> Any:
        cfg = self.cfg
        if not cfg.watermark_width_is_percent:
            return self._prepared_watermark

        target_w = max(1, image_width * cfg.watermark_width // 100)
        with self._wm_cache_lock:
            cached = self._wm_cache.get(target_w)
            if cached is not None:
                self._wm_cache.move_to_end(target_w)  # type: ignore[attr-defined]
                return cached

        base_wm = self._prepared_watermark
        target_h = max(1, target_w * base_wm.height // base_wm.width)
        scaled = (
            base_wm
            if (target_w == base_wm.width and target_h == base_wm.height)
            else base_wm.resize((target_w, target_h), resample=self.resample_filter)
        )
        scaled.load()

        with self._wm_cache_lock:
            self._wm_cache[target_w] = scaled
            self._wm_cache.move_to_end(target_w)  # type: ignore[attr-defined]
            if len(self._wm_cache) > self._WM_CACHE_MAX_SIZE:
                self._wm_cache.popitem(last=False)  # type: ignore[call-arg]
        return scaled

    def _composite_watermark(self, img: Any, wm: Any, px: int, py: int) -> None:
        iw, ih = img.size
        ww, wh = wm.size

        dst_x0 = max(0, px)
        dst_y0 = max(0, py)
        dst_x1 = min(iw, px + ww)
        dst_y1 = min(ih, py + wh)
        if dst_x0 >= dst_x1 or dst_y0 >= dst_y1:
            return

        src_x0 = dst_x0 - px
        src_y0 = dst_y0 - py
        src_x1 = src_x0 + (dst_x1 - dst_x0)
        src_y1 = src_y0 + (dst_y1 - dst_y0)

        wm_crop = (
            wm
            if (src_x0 == 0 and src_y0 == 0 and src_x1 == ww and src_y1 == wh)
            else wm.crop((src_x0, src_y0, src_x1, src_y1))
        )

        if img.mode == "RGBA":
            region = img.crop((dst_x0, dst_y0, dst_x1, dst_y1))
            blended = self._Image.alpha_composite(region, wm_crop)
            img.paste(blended, (dst_x0, dst_y0))
        else:
            img.paste(wm_crop, (dst_x0, dst_y0), mask=wm_crop)

    def _resolve_output_spec(
        self, source_ext: str, detected_pil_format: Optional[str]
    ) -> Tuple[str, str, str]:
        """确定单张图片最终使用的 (PIL 格式, 扩展名, MIME 类型)。"""
        out_fmt = self.cfg.output_format
        src_ext_clean = source_ext.lower().lstrip(".")

        if out_fmt == "keep":
            if src_ext_clean in _FORMAT_INFO:
                save_fmt, _, mime = _FORMAT_INFO[src_ext_clean]
                return save_fmt, src_ext_clean, mime
            pil_key = (detected_pil_format or "jpeg").lower()
            if pil_key in _FORMAT_INFO:
                return _FORMAT_INFO[pil_key]
            return "JPEG", "jpg", "image/jpeg"

        save_fmt, canonical_ext, mime = _FORMAT_INFO[out_fmt]
        if save_fmt == "JPEG" and src_ext_clean in ("jpg", "jpeg"):
            return save_fmt, src_ext_clean, mime
        return save_fmt, canonical_ext, mime

    def _extract_safe_metadata(self, src_img: Any) -> Tuple[Optional[bytes], Optional[bytes], Any]:
        """只读提取 ICC、DPI 与方向校正后的 EXIF（不原地修改 src_img 缓存的 Exif，并将非 1 的 Orientation 重置为 1）。"""
        icc_profile = src_img.info.get("icc_profile")
        if not isinstance(icc_profile, (bytes, bytearray)):
            icc_profile = None
        else:
            icc_profile = bytes(icc_profile)

        dpi = src_img.info.get("dpi")
        raw_exif = src_img.info.get("exif")
        exif_out: Optional[bytes] = None

        if isinstance(raw_exif, (bytes, bytearray)) and raw_exif:
            try:
                exif_copy = self._Image.Exif()
                exif_copy.load(bytes(raw_exif))
                orientation = exif_copy.get(274)
                if orientation is None or orientation == 1:
                    exif_out = bytes(raw_exif)
                else:
                    exif_copy[274] = 1
                    exif_out = exif_copy.tobytes()
            except Exception:
                # 无法安全重置 Orientation 时宁可剥离损坏 EXIF，避免阅读器二次旋转
                exif_out = None

        return icc_profile, exif_out, dpi

    def _convert_image_and_icc(
        self,
        oriented: Any,
        has_alpha: bool,
        icc_profile: Optional[bytes],
        warnings_out: Optional[List[str]] = None,
    ) -> Tuple[Any, Optional[bytes]]:
        """将图像转换为 RGB/RGBA 工作模式，并确保输出的 ICC Profile 与输出色彩空间严格一致。"""
        target_mode = "RGBA" if has_alpha else "RGB"

        def _warn(msg: str) -> None:
            if warnings_out is not None:
                warnings_out.append(msg)

        def _plain_convert(src: Any) -> Any:
            if target_mode == "RGBA":
                return src.convert("RGBA")
            if src.mode == "RGB":
                return src.copy()
            return src.convert("RGB")

        if not icc_profile:
            return _plain_convert(oriented), None

        if self._ImageCms is None or self._srgb_profile is None:
            _warn(tr("warn_no_imagecms"))
            return _plain_convert(oriented), None

        try:
            src_prof = self._ImageCms.ImageCmsProfile(BytesIO(icc_profile))
            icc_space = (getattr(src_prof.profile, "xcolor_space", "") or "").strip().upper()
        except Exception:
            _warn(tr("warn_icc_parse"))
            return _plain_convert(oriented), None

        mode = oriented.mode
        # 1. 源像素与 ICC 均为 RGB 色彩空间（含基于 RGB 调色板的 P/PA）：可直接无损保留原 RGB ICC
        if mode in ("RGB", "RGBA", "RGBa", "P", "PA") and icc_space == "RGB":
            return _plain_convert(oriented), icc_profile

        # 2. 源像素与 ICC 色彩空间匹配但非 RGB（如 CMYK、L/LA 灰度、LAB）：通过 ImageCms 真正转换到 sRGB
        intent = getattr(
            getattr(self._ImageCms, "Intent", None), "PERCEPTUAL", 0
        )
        mode_matches_icc = (
            (mode == "CMYK" and icc_space == "CMYK")
            or (mode in ("L", "LA", "La", "1") and icc_space == "GRAY")
            or (mode == "LAB" and icc_space == "LAB")
        )
        if mode_matches_icc:
            try:
                if has_alpha and mode in ("LA", "La"):
                    la_img = oriented if mode == "LA" else oriented.convert("LA")
                    try:
                        l_chan, a_chan = la_img.split()
                        rgb_img = self._ImageCms.profileToProfile(
                            l_chan,
                            src_prof,
                            self._srgb_profile,
                            renderingIntent=intent,
                            outputMode="RGB",
                        )
                        try:
                            r_c, g_c, b_c = rgb_img.split()
                            rgba_img = self._Image.merge("RGBA", (r_c, g_c, b_c, a_chan))
                        finally:
                            rgb_img.close()
                        return rgba_img, self._srgb_icc_bytes
                    finally:
                        if la_img is not oriented:
                            la_img.close()
                elif has_alpha and mode in ("L", "1"):
                    # 含 tRNS 透明度的灰度图：先提取 alpha 通道，再对灰度像素做 ICC->sRGB 转换
                    rgba_tmp = oriented.convert("RGBA")
                    try:
                        a_chan = rgba_tmp.getchannel("A")
                    finally:
                        rgba_tmp.close()
                    l_src = oriented if mode == "L" else oriented.convert("L")
                    try:
                        rgb_img = self._ImageCms.profileToProfile(
                            l_src,
                            src_prof,
                            self._srgb_profile,
                            renderingIntent=intent,
                            outputMode="RGB",
                        )
                        try:
                            r_c, g_c, b_c = rgb_img.split()
                            rgba_img = self._Image.merge("RGBA", (r_c, g_c, b_c, a_chan))
                        finally:
                            rgb_img.close()
                        return rgba_img, self._srgb_icc_bytes
                    finally:
                        if l_src is not oriented:
                            l_src.close()
                else:
                    cms_src = oriented if mode != "1" else oriented.convert("L")
                    try:
                        rgb_img = self._ImageCms.profileToProfile(
                            cms_src,
                            src_prof,
                            self._srgb_profile,
                            renderingIntent=intent,
                            outputMode="RGB",
                        )
                    finally:
                        if cms_src is not oriented:
                            cms_src.close()
                    if target_mode == "RGBA":
                        try:
                            rgba_img = rgb_img.convert("RGBA")
                        finally:
                            rgb_img.close()
                        return rgba_img, self._srgb_icc_bytes
                    return rgb_img, self._srgb_icc_bytes
            except Exception as exc:
                _warn(
                    tr("warn_icc_convert", space=icc_space, exc=exc)
                )
                return _plain_convert(oriented), None

        # 3. 嵌入的 ICC 色彩空间与源图像模式或目标 RGB 色彩空间不匹配：严禁原样写入，剥离并报告
        _warn(
            tr("warn_icc_mismatch", space=icc_space or "UNKNOWN", mode=mode)
        )
        return _plain_convert(oriented), None

    def process_image_bytes(
        self,
        image_data: bytes,
        source_ext: str = "",
        warnings_out: Optional[List[str]] = None,
    ) -> Tuple[bytes, str, str, str]:
        """为单张图片执行动画检测、EXIF 方向校正、tRNS 透明与 ICC 色彩空间转换后添加水印。"""
        cfg = self.cfg

        with BytesIO(image_data) as in_io, self._Image.open(in_io) as src_img:
            n_frames = getattr(src_img, "n_frames", 1)
            is_animated = bool(getattr(src_img, "is_animated", False)) or (
                isinstance(n_frames, int) and n_frames > 1
            )
            if is_animated:
                raise AnimatedImageSkipped(
                    tr("skip_animated", frames=n_frames)
                )

            save_fmt, target_ext, target_mime = self._resolve_output_spec(
                source_ext, src_img.format
            )
            icc_profile, exif_out, dpi = self._extract_safe_metadata(src_img)
            src_transparency = src_img.info.get("transparency")

            # 执行 EXIF Orientation 像素级方向校正，防止水印位置错乱或保存后倒置
            oriented = self._ImageOps.exif_transpose(src_img)
            try:
                if (
                    src_transparency is not None
                    and "transparency" not in oriented.info
                    and oriented.mode == src_img.mode
                ):
                    oriented.info["transparency"] = src_transparency

                has_transparency_info = (
                    "transparency" in oriented.info
                    and oriented.info.get("transparency") is not None
                )
                has_alpha = (
                    oriented.mode in ("RGBA", "LA", "PA", "RGBa", "La")
                    or bool(getattr(oriented, "has_transparency_data", False))
                    or has_transparency_info
                )
                img, out_icc_profile = self._convert_image_and_icc(
                    oriented, has_alpha, icc_profile, warnings_out=warnings_out
                )
            finally:
                if oriented is not src_img:
                    oriented.close()

        try:
            iw, ih = img.size
            wm_p = self._get_scaled_watermark(iw)

            mx = (
                iw * cfg.watermark_x_margin // 100
                if cfg.watermark_x_margin_is_percent
                else cfg.watermark_x_margin
            )
            my = (
                ih * cfg.watermark_y_margin // 100
                if cfg.watermark_y_margin_is_percent
                else cfg.watermark_y_margin
            )
            px = mx if cfg.watermark_x_begin == "left" else iw - wm_p.width - mx
            py = my if cfg.watermark_y_begin == "top" else ih - wm_p.height - my

            self._composite_watermark(img, wm_p, px, py)

            if save_fmt == "JPEG" and img.mode != "RGB":
                if img.mode == "RGBA":
                    bg = self._Image.new("RGB", img.size, (255, 255, 255))
                    bg.paste(img, mask=img.getchannel("A"))
                    img.close()
                    img = bg
                else:
                    converted = img.convert("RGB")
                    img.close()
                    img = converted

            meta_kwargs: Dict[str, Any] = {}
            if out_icc_profile:
                meta_kwargs["icc_profile"] = out_icc_profile
            else:
                img.info.pop("icc_profile", None)
            if exif_out and save_fmt in ("JPEG", "WEBP", "PNG"):
                meta_kwargs["exif"] = exif_out
            if dpi and save_fmt in ("JPEG", "PNG"):
                meta_kwargs["dpi"] = dpi

            def _save_with_meta(target_img: Any, fmt: str, base_kwargs: Dict[str, Any]) -> bytes:
                if not out_icc_profile:
                    target_img.info.pop("icc_profile", None)
                with BytesIO() as out_io:
                    try:
                        target_img.save(out_io, format=fmt, **base_kwargs, **meta_kwargs)
                        return out_io.getvalue()
                    except Exception:
                        # 极少数损坏的 EXIF/ICC 元数据可能导致底层编码器拒绝，回退为不携带损坏元数据重试
                        target_img.info.pop("icc_profile", None)
                        target_img.info.pop("exif", None)
                        out_io.seek(0)
                        out_io.truncate(0)
                        target_img.save(out_io, format=fmt, **base_kwargs)
                        return out_io.getvalue()

            if save_fmt == "WEBP":
                if not self._pil_features.check("webp"):
                    raise RuntimeError(tr("err_no_webp_encoder"))
                out_bytes = _save_with_meta(
                    img, "WEBP", {"quality": cfg.output_quality, "method": 4}
                )
            elif save_fmt == "PNG" and self._imagequant is not None:
                quantized = self._imagequant.quantize_pil_image(
                    img, max_quality=cfg.output_quality
                )
                try:
                    out_bytes = _save_with_meta(quantized, "PNG", {})
                finally:
                    if hasattr(quantized, "close"):
                        quantized.close()
            elif save_fmt == "PNG":
                out_bytes = _save_with_meta(img, "PNG", {"optimize": True})
            else:
                out_bytes = _save_with_meta(
                    img,
                    save_fmt,
                    {"quality": cfg.output_quality, "optimize": True},
                )

            return out_bytes, save_fmt, target_ext, target_mime
        finally:
            img.close()


# ==========================================
# 5. 原生 HTML 解析器引擎（按容器路径精准匹配 + 空元素安全）
# ==========================================
class NativeEpubHTMLParser(HTMLParser):
    """轻量级 EPUB HTML 图片提取与黑名单过滤器。"""

    def __init__(
        self,
        wm_config: SigilWatermarker,
        img_href_map: Dict[str, str],
        img_basename_map: Dict[str, str],
        current_html_href: str = "",
    ) -> None:
        super().__init__(convert_charrefs=True)
        self.exclude_classes = wm_config.exclude_classes
        self.exclude_tags = wm_config.exclude_tags
        self.exclude_images = wm_config.exclude_images
        self.img_href_map = img_href_map
        self.img_basename_map = img_basename_map
        self.current_html_href = current_html_href

        self.extracted_ids: Set[str] = set()
        self.skipped_ids: Set[str] = set()

        self._excluded_tag_depth = 0
        self._excluded_class_depth = 0
        self._tag_stack: List[Tuple[str, bool, int]] = []

    def _match_attrs(
        self, tag: str, attrs: List[Tuple[str, Optional[str]]]
    ) -> Tuple[bool, int, Optional[str]]:
        tag_hit = tag in self.exclude_tags
        class_hits = 0
        src: Optional[str] = None

        for key, value in attrs:
            if key == "class" and value:
                if self.exclude_classes:
                    for cls_name in value.split():
                        if cls_name in self.exclude_classes:
                            class_hits += 1
            elif src is None and key in ("src", "xlink:href", "href") and value:
                src = value

        return tag_hit, class_hits, src

    def _lookup_image_id(self, src: str) -> Optional[str]:
        # 优先按当前 HTML 基准解析完整容器路径，避免跨子目录同名图冲突
        if self.current_html_href:
            norm_path, _ = normalize_epub_path(self.current_html_href, src)
            if norm_path:
                img_id = self.img_href_map.get(norm_path) or self.img_href_map.get(
                    norm_path.lower()
                )
                if img_id:
                    return img_id
        img_basename = normalize_href_basename(src)
        return self.img_basename_map.get(img_basename)

    def _record_image(self, tag: str, src: Optional[str]) -> None:
        if tag not in ("img", "image") or not src:
            return

        img_id = self._lookup_image_id(src)
        if img_id is None:
            return

        img_basename = normalize_href_basename(src)
        if (
            self._excluded_tag_depth > 0
            or self._excluded_class_depth > 0
            or img_basename in self.exclude_images
        ):
            self.skipped_ids.add(img_id)
        else:
            self.extracted_ids.add(img_id)

    def handle_starttag(
        self, tag: str, attrs: List[Tuple[str, Optional[str]]]
    ) -> None:
        tag = tag.lower()
        tag_hit, class_hits, src = self._match_attrs(tag, attrs)

        if tag_hit:
            self._excluded_tag_depth += 1
        if class_hits:
            self._excluded_class_depth += class_hits

        if tag in _VOID_ELEMENTS:
            self._record_image(tag, src)
            if tag_hit:
                self._excluded_tag_depth -= 1
            if class_hits:
                self._excluded_class_depth -= class_hits
            return

        self._tag_stack.append((tag, tag_hit, class_hits))
        self._record_image(tag, src)

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag in _VOID_ELEMENTS:
            return

        for idx in range(len(self._tag_stack) - 1, -1, -1):
            if self._tag_stack[idx][0] == tag:
                for _, pt_hit, pc_hits in self._tag_stack[idx:]:
                    if pt_hit:
                        self._excluded_tag_depth -= 1
                    if pc_hits:
                        self._excluded_class_depth -= pc_hits
                del self._tag_stack[idx:]
                break

    def handle_startendtag(
        self, tag: str, attrs: List[Tuple[str, Optional[str]]]
    ) -> None:
        tag = tag.lower()
        tag_hit, class_hits, src = self._match_attrs(tag, attrs)

        if tag_hit:
            self._excluded_tag_depth += 1
        if class_hits:
            self._excluded_class_depth += class_hits

        self._record_image(tag, src)

        if tag_hit:
            self._excluded_tag_depth -= 1
        if class_hits:
            self._excluded_class_depth -= class_hits


# ==========================================
# 6. 事务安全 EPUB 清单与引用提交管理器
# ==========================================
class EpubResourceCommitter:
    """
    Fail-Closed 事务安全提交管理器（参考 CompressImg-Pro 标准架构）：
    - 所有修改先暂存至临时目录，全批次无误后再原子化提交；
    - 跨格式转换前强制预检全书 Manifest / XHTML / SVG / CSS（任何读取或解码失败直接中止）；
    - 禁止同事务内同路径/同 ID 先删后增，防止 Sigil PluginRunner 误删同名新资源；
    - 完整迁移并校验 EPUB 3 Manifest properties / fallback / media-overlay，执行三色 DFS 环检测；
    - 基于词法级扫描器更新全书 XHTML/SVG/CSS/srcset/inline-style 与 OPF 封面元数据。
    """

    def __init__(self, bk: Any) -> None:
        self.bk = bk
        self.temp_dir: Optional[tempfile.TemporaryDirectory] = None
        self.has_modified = False

        self._existing_ids: Set[str] = set()
        self._existing_bookpaths: Set[str] = set()
        self._session_deleted_ids: Set[str] = set()
        self._session_deleted_bookpaths: Set[str] = set()
        self._manifest_inventory_complete = False

        self._cached_html_contents: Optional[List[Tuple[str, str, str, bool]]] = None
        self._cached_css_contents: Optional[List[Tuple[str, str, str, bool]]] = None

        self.staged_inplace: List[Dict[str, Any]] = []
        self.staged_renames: List[Dict[str, Any]] = []
        self.staged_add_delete: List[Dict[str, Any]] = []
        self.staged_id_map: Dict[str, str] = {}
        self.staged_href_map: Dict[str, str] = {}
        self.staged_bookpath_map: Dict[str, str] = {}

        self.updated_xhtml_count = 0
        self.updated_css_count = 0
        self.updated_cover_meta = False

        atexit.register(self.cleanup)

    def cleanup(self) -> None:
        try:
            atexit.unregister(self.cleanup)
        except Exception:
            pass
        if self.temp_dir is not None:
            try:
                self.temp_dir.cleanup()
            except Exception as exc:
                print(f"清理临时目录失败: {exc}")
            self.temp_dir = None

    def _ensure_temp_dir(self) -> Optional[tempfile.TemporaryDirectory]:
        if self.temp_dir is None:
            try:
                self.temp_dir = tempfile.TemporaryDirectory(prefix="sigil_wm_")
            except Exception as exc:
                print(f"创建临时暂存目录失败，将回退内存暂存: {exc}")
        return self.temp_dir

    def _write_temp_bytes(self, data: bytes, prefix: str = "wm_") -> Optional[str]:
        tdir = self._ensure_temp_dir()
        if tdir is None:
            return None
        candidate_path: Optional[str] = None
        try:
            with tempfile.NamedTemporaryFile(
                mode="wb", dir=tdir.name, prefix=prefix, suffix=".bin", delete=False
            ) as tf:
                candidate_path = tf.name
                tf.write(data)
            return candidate_path
        except Exception as exc:
            print(f"写入临时文件失败，回退内存暂存: {exc}")
            if candidate_path and os.path.exists(candidate_path):
                try:
                    os.unlink(candidate_path)
                except OSError:
                    pass
            return None

    @staticmethod
    def _read_staged_bytes(item: Dict[str, Any]) -> Optional[bytes]:
        temp_path = item.get("temp_path")
        if temp_path and os.path.exists(temp_path):
            with open(temp_path, "rb") as fh:
                return fh.read()
        return item.get("data")

    @staticmethod
    def _normalize_manifest_attr(val: Any) -> Optional[str]:
        if val is None:
            return None
        s = str(val).strip()
        return s if s else None

    def prepare_batch(self, need_cross_format_preflight: bool) -> None:
        """批次启动前 Fail-Closed 预检并清空上轮暂存状态。"""
        self.staged_inplace.clear()
        self.staged_renames.clear()
        self.staged_add_delete.clear()
        self.staged_id_map.clear()
        self.staged_href_map.clear()
        self.staged_bookpath_map.clear()
        self.updated_xhtml_count = 0
        self.updated_css_count = 0
        self.updated_cover_meta = False
        self._cached_html_contents = None
        self._cached_css_contents = None

        self._collect_manifest_ids_and_bookpaths()
        if need_cross_format_preflight:
            self._cached_html_contents = self._get_html_and_svg_contents(strict=True)
            self._cached_css_contents = self._get_css_contents(strict=True)

    def _collect_manifest_ids_and_bookpaths(self) -> None:
        self._manifest_inventory_complete = False
        existing_ids = set(self._session_deleted_ids)
        existing_bookpaths = set(self._session_deleted_bookpaths)
        has_bookpath = hasattr(self.bk, "id_to_bookpath")

        try:
            manifest_entries = list(self.bk.manifest_iter())
        except Exception as exc:
            raise RuntimeError(
                f"收集全书 Manifest ID 与 Bookpath 失败 (manifest_iter 异常): {exc}"
            ) from exc

        for item_id, raw_href, _ in manifest_entries:
            if not item_id:
                raise RuntimeError(
                    f"Manifest 存在无效空 ID 条目 (href='{raw_href}')，禁止继续生成新条目"
                )
            existing_ids.add(item_id)
            if has_bookpath:
                try:
                    bp = self.bk.id_to_bookpath(item_id)
                except Exception as bp_err:
                    raise RuntimeError(
                        f"获取 Manifest 条目 '{item_id}' ({raw_href}) 的 Bookpath 失败: {bp_err}"
                    ) from bp_err
                if not bp:
                    raise RuntimeError(
                        f"Manifest 条目 '{item_id}' ({raw_href}) 返回空 Bookpath，禁止继续生成新条目"
                    )
            else:
                bp = raw_href
                if not bp:
                    raise RuntimeError(
                        f"Manifest 条目 '{item_id}' 缺少有效 href 路径，禁止继续生成新条目"
                    )
            existing_bookpaths.add(canonical_epub_path(bp).lower())

        self._existing_ids = existing_ids
        self._existing_bookpaths = existing_bookpaths
        self._manifest_inventory_complete = True

    def _get_html_and_svg_contents(
        self, strict: bool = False
    ) -> List[Tuple[str, str, str, bool]]:
        text_files: List[Tuple[str, str]] = []
        seen_ids: Set[str] = set()

        if hasattr(self.bk, "text_iter"):
            try:
                for html_id, raw_href in self.bk.text_iter():
                    text_files.append((html_id, canonical_epub_path(raw_href)))
                    seen_ids.add(html_id)
            except Exception as exc:
                if strict:
                    raise RuntimeError(f"遍历电子书 Spine 文本列表失败: {exc}") from exc

        if hasattr(self.bk, "manifest_iter"):
            try:
                for item_id, raw_href, item_mime in self.bk.manifest_iter():
                    if item_id in seen_ids:
                        continue
                    lower_href = (raw_href or "").lower()
                    if (
                        item_mime in ("image/svg+xml", "application/xhtml+xml", "text/html")
                        or lower_href.endswith((".svg", ".xhtml", ".html", ".htm"))
                    ):
                        text_files.append((item_id, canonical_epub_path(raw_href)))
                        seen_ids.add(item_id)
            except Exception as exc:
                if strict:
                    raise RuntimeError(
                        f"遍历电子书 Manifest 收集 XHTML/SVG 列表失败: {exc}"
                    ) from exc

        contents: List[Tuple[str, str, str, bool]] = []
        read_failures: List[str] = []
        for file_id, file_href in text_files:
            try:
                data = self.bk.readfile(file_id)
                if data is None:
                    if strict:
                        read_failures.append(f"文件 '{file_href}' (ID: {file_id}): 返回空数据")
                    continue
                text, is_bytes = safe_decode_text(data, strict=strict)
                contents.append((file_id, file_href, text, is_bytes))
            except Exception as exc:
                if strict:
                    read_failures.append(f"文件 '{file_href}' (ID: {file_id}): {exc}")
                else:
                    print(f"读取文本/SVG 文件 {file_href} 失败: {exc}")

        if strict and read_failures:
            detail = "\n".join(f"  - {line}" for line in read_failures)
            raise RuntimeError(
                f"全书 XHTML/SVG 引用收集不完整，以下 {len(read_failures)} 个文件读取/解码失败，已中止格式转换：\n{detail}"
            )
        return contents

    def _get_css_contents(
        self, strict: bool = False
    ) -> List[Tuple[str, str, str, bool]]:
        css_files: List[Tuple[str, str]] = []
        seen_ids: Set[str] = set()

        if hasattr(self.bk, "css_iter"):
            try:
                for css_id, raw_css_href in self.bk.css_iter():
                    css_files.append((css_id, canonical_epub_path(raw_css_href)))
                    seen_ids.add(css_id)
            except Exception as exc:
                if strict:
                    raise RuntimeError(f"遍历电子书 CSS 列表失败: {exc}") from exc

        if hasattr(self.bk, "manifest_iter"):
            try:
                for item_id, raw_href, item_mime in self.bk.manifest_iter():
                    if item_id in seen_ids:
                        continue
                    if (
                        (item_mime or "").strip().lower() == "text/css"
                        or (raw_href or "").lower().endswith(".css")
                    ):
                        css_files.append((item_id, canonical_epub_path(raw_href)))
                        seen_ids.add(item_id)
            except Exception as exc:
                if strict:
                    raise RuntimeError(
                        f"遍历电子书 Manifest 收集 CSS 列表失败: {exc}"
                    ) from exc

        contents: List[Tuple[str, str, str, bool]] = []
        read_failures: List[str] = []
        for css_id, css_href in css_files:
            try:
                data = self.bk.readfile(css_id)
                if data is None:
                    if strict:
                        read_failures.append(f"CSS 文件 '{css_href}' (ID: {css_id}): 返回空数据")
                    continue
                text, is_bytes = safe_decode_text(data, strict=strict)
                contents.append((css_id, css_href, text, is_bytes))
            except Exception as exc:
                if strict:
                    read_failures.append(f"CSS 文件 '{css_href}' (ID: {css_id}): {exc}")
                else:
                    print(f"读取 CSS 文件 {css_href} 失败: {exc}")

        if strict and read_failures:
            detail = "\n".join(f"  - {line}" for line in read_failures)
            raise RuntimeError(
                f"全书外部 CSS 引用收集不完整，以下 {len(read_failures)} 个文件读取/解码失败，已中止格式转换：\n{detail}"
            )
        return contents

    def stage_processed_image(
        self,
        img_id: str,
        out_bytes: bytes,
        actual_pil_fmt: str,
        target_ext: str,
        target_mime: str,
    ) -> None:
        """将单张已加水印图片暂存（区分原地覆写 vs 跨格式/MIME 变更）。"""
        has_bookpath = hasattr(self.bk, "id_to_bookpath")
        old_href = canonical_epub_path(self.bk.id_to_href(img_id))
        old_bookpath = (
            canonical_epub_path(self.bk.id_to_bookpath(img_id))
            if has_bookpath
            else old_href
        )
        old_basename = posixpath.basename(old_bookpath)
        old_bookpath_dir = posixpath.dirname(old_bookpath)
        old_href_dir = posixpath.dirname(old_href)

        old_mime = None
        if hasattr(self.bk, "id_to_mime"):
            try:
                old_mime = self.bk.id_to_mime(img_id)
            except Exception:
                pass
        if not old_mime:
            old_mime = get_image_mime(old_basename)

        old_mime_norm = normalize_image_mime(old_mime)
        target_mime_norm = normalize_image_mime(target_mime)
        old_raw_ext = old_basename.rsplit(".", 1)[-1] if "." in old_basename else ""
        old_ext_norm = "JPEG" if old_raw_ext.upper() == "JPG" else old_raw_ext.upper()
        target_fmt_norm = "JPEG" if actual_pil_fmt.upper() == "JPG" else actual_pil_fmt.upper()

        mime_changed = bool(target_mime_norm and old_mime_norm and target_mime_norm != old_mime_norm)
        fmt_changed = mime_changed or (bool(old_ext_norm) and target_fmt_norm != old_ext_norm) or (not old_ext_norm)

        if not fmt_changed:
            temp_path = self._write_temp_bytes(out_bytes, prefix="inp_")
            self.staged_inplace.append({
                "id": img_id,
                "temp_path": temp_path,
                "data": None if temp_path else out_bytes,
            })
            return

        new_ext = "jpg" if target_fmt_norm == "JPEG" else target_ext.lower().lstrip(".")
        name_part = old_basename.rsplit(".", 1)[0] if "." in old_basename else old_basename
        candidate_basename = f"{name_part}.{new_ext}" if new_ext else name_part
        candidate_bookpath = (
            canonical_epub_path(posixpath.join(old_bookpath_dir, candidate_basename))
            if old_bookpath_dir
            else candidate_basename
        )
        candidate_href = (
            canonical_epub_path(posixpath.join(old_href_dir, candidate_basename))
            if old_href_dir
            else candidate_basename
        )

        temp_path = self._write_temp_bytes(out_bytes, prefix="ren_")
        old_props = self.bk.id_to_properties(img_id) if hasattr(self.bk, "id_to_properties") else None
        old_fallback = self.bk.id_to_fallback(img_id) if hasattr(self.bk, "id_to_fallback") else None
        old_overlay = self.bk.id_to_overlay(img_id) if hasattr(self.bk, "id_to_overlay") else None

        self.staged_renames.append({
            "id": img_id,
            "old_href": old_href,
            "old_bookpath": old_bookpath,
            "old_href_dir": old_href_dir,
            "old_bookpath_dir": old_bookpath_dir,
            "old_mime": old_mime,
            "fmt_changed": True,
            "actual_fmt": target_fmt_norm,
            "target_mime": target_mime,
            "name_part": name_part,
            "new_ext": new_ext,
            "candidate_basename": candidate_basename,
            "candidate_bookpath": candidate_bookpath,
            "candidate_href": candidate_href,
            "properties": old_props,
            "fallback": old_fallback,
            "overlay": old_overlay,
            "temp_path": temp_path,
            "data": None if temp_path else out_bytes,
        })

    @staticmethod
    def _resolve_item_mime(item: Dict[str, Any], basename: Optional[str] = None) -> Optional[str]:
        if item.get("fmt_changed"):
            actual_fmt = (item.get("actual_fmt") or "").upper()
            if actual_fmt in _FORMAT_TO_MIME:
                return _FORMAT_TO_MIME[actual_fmt]
            if item.get("target_mime"):
                return item["target_mime"]
            return get_image_mime(basename or item.get("new_basename") or item.get("candidate_basename"))
        if item.get("old_mime"):
            return item["old_mime"]
        return get_image_mime(basename or item.get("new_basename") or item.get("candidate_basename"))

    def _iter_manifest_epub3_snapshot(self) -> Dict[str, Dict[str, Optional[str]]]:
        snapshot: Dict[str, Dict[str, Optional[str]]] = {}
        has_mime = hasattr(self.bk, "id_to_mime")
        has_props = hasattr(self.bk, "id_to_properties")
        has_fb = hasattr(self.bk, "id_to_fallback")
        has_ov = hasattr(self.bk, "id_to_overlay")

        def _norm_mime(val: Any) -> Optional[str]:
            norm = self._normalize_manifest_attr(val)
            return norm.lower() if norm else None

        if hasattr(self.bk, "manifest_epub3_iter"):
            for entry in list(self.bk.manifest_epub3_iter()):
                mid = entry[0]
                raw_mime = entry[2] if len(entry) >= 3 and entry[2] else (self.bk.id_to_mime(mid) if has_mime else None)
                props = self._normalize_manifest_attr(entry[3]) if len(entry) >= 4 else (
                    self._normalize_manifest_attr(self.bk.id_to_properties(mid)) if has_props else None
                )
                fb = self._normalize_manifest_attr(entry[4]) if len(entry) >= 5 else (
                    self._normalize_manifest_attr(self.bk.id_to_fallback(mid)) if has_fb else None
                )
                ov = self._normalize_manifest_attr(entry[5]) if len(entry) >= 6 else (
                    self._normalize_manifest_attr(self.bk.id_to_overlay(mid)) if has_ov else None
                )
                snapshot[mid] = {"mime": _norm_mime(raw_mime), "properties": props, "fallback": fb, "overlay": ov}
        else:
            for entry in list(self.bk.manifest_iter()):
                mid = entry[0]
                raw_mime = entry[2] if len(entry) >= 3 and entry[2] else (self.bk.id_to_mime(mid) if has_mime else None)
                props = self._normalize_manifest_attr(self.bk.id_to_properties(mid)) if has_props else None
                fb = self._normalize_manifest_attr(self.bk.id_to_fallback(mid)) if has_fb else None
                ov = self._normalize_manifest_attr(self.bk.id_to_overlay(mid)) if has_ov else None
                snapshot[mid] = {"mime": _norm_mime(raw_mime), "properties": props, "fallback": fb, "overlay": ov}
        return snapshot

    @staticmethod
    def _validate_fallback_acyclic(fallback_graph: Dict[str, str], stage: str = "校验") -> None:
        """三色 DFS 环检测，禁止任何 EPUB 3 fallback 循环引用。"""
        state: Dict[str, int] = {}
        for start in fallback_graph:
            if state.get(start, 0) != 0:
                continue
            path: List[str] = []
            path_index: Dict[str, int] = {}
            cur: Optional[str] = start
            while cur is not None:
                st = state.get(cur, 0)
                if st == 1:
                    cycle_chain = " -> ".join(path[path_index[cur] :] + [cur])
                    raise RuntimeError(
                        f"EPUB 3 Manifest fallback 存在循环引用（{stage}）：{cycle_chain}，已中止提交。"
                    )
                if st == 2:
                    break
                state[cur] = 1
                path_index[cur] = len(path)
                path.append(cur)
                cur = fallback_graph.get(cur)
            for node in path:
                state[node] = 2

    def _set_and_verify_manifest_attrs(
        self,
        item_id: str,
        label: str,
        props: Optional[str],
        fallback: Optional[str],
        overlay: Optional[str],
    ) -> None:
        if not hasattr(self.bk, "set_manifest_epub3_attributes"):
            raise RuntimeError(
                f"条目 '{label}' (ID: {item_id}) 无法回写 EPUB 3 Manifest 属性：缺少 set_manifest_epub3_attributes 接口。"
            )
        try:
            self.bk.set_manifest_epub3_attributes(
                item_id, properties=props, fallback=fallback, overlay=overlay
            )
        except TypeError:
            self.bk.set_manifest_epub3_attributes(item_id, props, fallback, overlay)
        except Exception as err:
            raise RuntimeError(
                f"回写条目 '{label}' (ID: {item_id}) 的 EPUB 3 Manifest 属性失败: {err}"
            ) from err

        lost_attrs: List[str] = []
        if props is not None or hasattr(self.bk, "id_to_properties"):
            actual_p = self._normalize_manifest_attr(self.bk.id_to_properties(item_id)) if hasattr(self.bk, "id_to_properties") else None
            if actual_p != props:
                lost_attrs.append(f"properties 期望={props!r} 实际={actual_p!r}")
        if fallback is not None or hasattr(self.bk, "id_to_fallback"):
            actual_f = self._normalize_manifest_attr(self.bk.id_to_fallback(item_id)) if hasattr(self.bk, "id_to_fallback") else None
            if actual_f != fallback:
                lost_attrs.append(f"fallback 期望={fallback!r} 实际={actual_f!r}")
        if overlay is not None or hasattr(self.bk, "id_to_overlay"):
            actual_o = self._normalize_manifest_attr(self.bk.id_to_overlay(item_id)) if hasattr(self.bk, "id_to_overlay") else None
            if actual_o != overlay:
                lost_attrs.append(f"media-overlay 期望={overlay!r} 实际={actual_o!r}")
        if lost_attrs:
            raise RuntimeError(
                f"条目 '{label}' (ID: {item_id}) 回写 EPUB 3 Manifest 属性后校验不一致 ({'; '.join(lost_attrs)})，已中止提交。"
            )

    def _verify_final_manifest_integrity(self) -> None:
        final_snapshot = self._iter_manifest_epub3_snapshot()
        final_ids = set(final_snapshot.keys())
        final_fallback_graph: Dict[str, str] = {}

        for mid, attrs in final_snapshot.items():
            fb = attrs["fallback"]
            ov = attrs["overlay"]
            if fb is not None:
                if fb not in final_ids or fb == mid or fb in self._session_deleted_ids:
                    raise RuntimeError(
                        f"最终 Manifest 校验失败：条目 '{mid}' 的 fallback='{fb}' 未指向有效条目。"
                    )
                final_fallback_graph[mid] = fb
            if ov is not None:
                if ov not in final_ids or ov == mid or ov in self._session_deleted_ids:
                    raise RuntimeError(
                        f"最终 Manifest 校验失败：条目 '{mid}' 的 media-overlay='{ov}' 未指向有效条目。"
                    )
                ov_mime = final_snapshot[ov].get("mime")
                if ov_mime != "application/smil+xml":
                    raise RuntimeError(
                        f"最终 Manifest 校验失败：条目 '{mid}' 的 media-overlay='{ov}' 目标 MIME 为 {ov_mime!r}，必须为 'application/smil+xml'。"
                    )

        self._validate_fallback_acyclic(final_fallback_graph, stage="最终全量验证")

    def _resolve_staged_renames(self) -> None:
        if not self._manifest_inventory_complete:
            raise RuntimeError("Manifest ID 与 Bookpath 收集未完成或已失败，禁止生成新条目。")

        self.staged_add_delete = []
        self.staged_id_map = {}
        self.staged_href_map = {}
        self.staged_bookpath_map = {}

        has_addbookpath = hasattr(self.bk, "addbookpath")
        vacating_bp_to_mime: Dict[str, str] = {}
        for item in self.staged_renames:
            old_bp_low = item["old_bookpath"].lower()
            vacating_bp_to_mime[old_bp_low] = normalize_image_mime(
                item.get("old_mime") or get_image_mime(item["old_bookpath"])
            )
            if old_bp_low not in self._session_deleted_bookpaths:
                self._existing_bookpaths.discard(old_bp_low)

        existing_basenames: Set[str] = set()
        if not has_addbookpath:
            for bp_low in self._existing_bookpaths:
                existing_basenames.add(posixpath.basename(bp_low))

        for item in self.staged_renames:
            name_part = item["name_part"]
            new_ext = item["new_ext"]
            old_bookpath_dir = item["old_bookpath_dir"]
            old_href_dir = item["old_href_dir"]

            clean_stem = re.sub(r"[^\w\-]", "_", name_part)
            base_new_id = f"img_{clean_stem}_{new_ext}" if new_ext else f"img_{clean_stem}"
            new_id = base_new_id
            id_counter = 1
            while new_id in self._existing_ids:
                new_id = f"{base_new_id}_{id_counter}"
                id_counter += 1
            self._existing_ids.add(new_id)

            new_basename = item["candidate_basename"]
            new_bookpath = item["candidate_bookpath"]
            new_href = item["candidate_href"]
            target_mime = normalize_image_mime(self._resolve_item_mime(item, new_basename))
            href_counter = 1

            def _is_path_blocked(bp_low: str, base_low: str) -> bool:
                if bp_low in self._existing_bookpaths or bp_low in self._session_deleted_bookpaths:
                    return True
                # 严禁复用 MIME 不兼容的待释放旧路径（防止同路径先删后增导致 Sigil 丢图）
                if bp_low in vacating_bp_to_mime and vacating_bp_to_mime[bp_low] != target_mime:
                    return True
                if not has_addbookpath and base_low in existing_basenames:
                    return True
                return False

            while _is_path_blocked(new_bookpath.lower(), new_basename.lower()):
                new_basename = f"{name_part}_{href_counter}.{new_ext}" if new_ext else f"{name_part}_{href_counter}"
                new_bookpath = (
                    canonical_epub_path(posixpath.join(old_bookpath_dir, new_basename))
                    if old_bookpath_dir
                    else new_basename
                )
                new_href = (
                    canonical_epub_path(posixpath.join(old_href_dir, new_basename))
                    if old_href_dir
                    else new_basename
                )
                href_counter += 1

            self._existing_bookpaths.add(new_bookpath.lower())
            if not has_addbookpath:
                existing_basenames.add(new_basename.lower())

            self.staged_id_map[item["id"]] = new_id
            self.staged_href_map[item["old_href"]] = new_href
            self.staged_bookpath_map[item["old_bookpath"]] = new_bookpath
            self.staged_add_delete.append({
                "id": item["id"],
                "old_href": item["old_href"],
                "old_bookpath": item["old_bookpath"],
                "old_mime": item.get("old_mime"),
                "fmt_changed": item.get("fmt_changed", False),
                "actual_fmt": item.get("actual_fmt"),
                "target_mime": item.get("target_mime"),
                "new_id": new_id,
                "new_basename": new_basename,
                "new_bookpath": new_bookpath,
                "properties": item["properties"],
                "fallback": item["fallback"],
                "overlay": item["overlay"],
                "temp_path": item["temp_path"],
                "data": item["data"],
            })

    def commit_all(self) -> List[str]:
        """原子化统一提交所有原地覆盖与跨格式改名变更，返回成功写入的最终 manifest ID 列表。"""
        if self.staged_renames:
            if not self._manifest_inventory_complete:
                raise RuntimeError("Manifest ID 与 Bookpath 收集不完整，禁止进入跨格式提交阶段。")
            if self._cached_html_contents is None:
                self._cached_html_contents = self._get_html_and_svg_contents(strict=True)
            if self._cached_css_contents is None:
                self._cached_css_contents = self._get_css_contents(strict=True)

        committed_ids: List[str] = []

        # 1. 提交同格式原地覆写
        for item in self.staged_inplace:
            data = self._read_staged_bytes(item)
            if not data:
                raise RuntimeError(f"未找到待覆盖图片 '{item['id']}' 的有效非空字节数据")
            self.bk.writefile(item["id"], data)
            item["data"] = None
            self.has_modified = True
            committed_ids.append(item["id"])

        # 2. 提交跨格式改名、Manifest 迁移与全书引用同步
        if self.staged_renames:
            self._resolve_staged_renames()
            committed_ids.extend(self._commit_renames_and_refs())

        return committed_ids

    def _commit_renames_and_refs(self) -> List[str]:
        old_bp_to_item = {item["old_bookpath"].lower(): item for item in self.staged_add_delete}
        reuse_inplace_items: List[Tuple[Dict[str, Any], Dict[str, Any]]] = []
        truly_new_items: List[Dict[str, Any]] = []
        reused_old_ids: Set[str] = set()

        for item in self.staged_add_delete:
            target_mime = normalize_image_mime(self._resolve_item_mime(item, item["new_basename"]))
            occupant = old_bp_to_item.get(item["new_bookpath"].lower())
            occupant_mime = (
                normalize_image_mime(occupant.get("old_mime") or get_image_mime(occupant["old_bookpath"]))
                if occupant is not None
                else ""
            )
            if occupant is not None and occupant["id"] not in reused_old_ids and occupant_mime == target_mime:
                reused_old_ids.add(occupant["id"])
                reuse_inplace_items.append((item, occupant))
            else:
                truly_new_items.append(item)

        # 提交前强制安全不变式校验（在修改 self.bk 前拦截任何潜在丢图/覆盖风险）
        to_delete_items = [it for it in self.staged_add_delete if it["id"] not in reused_old_ids]
        delete_ids = {it["id"] for it in to_delete_items}
        delete_bps_low = {it["old_bookpath"].lower() for it in to_delete_items}
        add_ids = {it["new_id"] for it in truly_new_items}
        add_bps_list = [it["new_bookpath"].lower() for it in truly_new_items]
        add_bps_low = set(add_bps_list)

        if not delete_ids.isdisjoint(reused_old_ids):
            raise RuntimeError(f"提交安全校验失败：待删除与原地复用 ID 冲突 ({delete_ids & reused_old_ids})")
        if not delete_ids.isdisjoint(add_ids):
            raise RuntimeError(f"提交安全校验失败：待删除与新增 ID 冲突 ({delete_ids & add_ids})")
        if not delete_bps_low.isdisjoint(add_bps_low):
            raise RuntimeError(f"提交安全校验失败：待删除与新增路径冲突 ({delete_bps_low & add_bps_low})")
        if len(add_bps_list) != len(add_bps_low):
            raise RuntimeError("提交安全校验失败：新增目标路径存在重复")
        if not add_bps_low.isdisjoint(self._session_deleted_bookpaths):
            raise RuntimeError(f"提交安全校验失败：新增路径与本会话历史已删路径冲突 ({add_bps_low & self._session_deleted_bookpaths})")
        if not add_ids.isdisjoint(self._session_deleted_ids):
            raise RuntimeError(f"提交安全校验失败：新增 ID 与本会话历史已删 ID 冲突 ({add_ids & self._session_deleted_ids})")
        for it in self.staged_add_delete:
            tp = it.get("temp_path")
            has_valid_temp = bool(tp and os.path.exists(tp) and os.path.getsize(tp) > 0)
            has_valid_mem = bool(it.get("data"))
            if not has_valid_temp and not has_valid_mem:
                raise RuntimeError(f"提交安全校验失败：图片 '{it['id']}' 暂存数据为空，已中止写入")

        # 构建全批次统一 ID 映射并校验 EPUB 3 properties/fallback/overlay 完整性与无环性
        unified_id_map = dict(self.staged_id_map)
        for item, occupant in reuse_inplace_items:
            unified_id_map[item["id"]] = occupant["id"]
        self.staged_id_map = dict(unified_id_map)

        manifest_snapshot = self._iter_manifest_epub3_snapshot()
        valid_manifest_ids = (set(manifest_snapshot.keys()) - delete_ids - self._session_deleted_ids) | add_ids

        def _remap_attr_id(raw_val: Any) -> Optional[str]:
            norm = self._normalize_manifest_attr(raw_val)
            return unified_id_map.get(norm, norm) if norm else None

        expected_fallback_graph: Dict[str, str] = {}
        expected_overlay_map: Dict[str, str] = {}

        new_item_targets = []
        for item in truly_new_items:
            target_id = item["new_id"]
            props = self._normalize_manifest_attr(item.get("properties"))
            remapped_fb = _remap_attr_id(item.get("fallback"))
            remapped_ov = _remap_attr_id(item.get("overlay"))
            new_item_targets.append((item, props, remapped_fb, remapped_ov))
            if remapped_fb:
                expected_fallback_graph[target_id] = remapped_fb
            if remapped_ov:
                expected_overlay_map[target_id] = remapped_ov

        reuse_item_targets = []
        reuse_needs_attr_write = False
        for item, occupant in reuse_inplace_items:
            reuse_id = occupant["id"]
            props = self._normalize_manifest_attr(item.get("properties"))
            remapped_fb = _remap_attr_id(item.get("fallback"))
            remapped_ov = _remap_attr_id(item.get("overlay"))
            occ_props = self._normalize_manifest_attr(occupant.get("properties"))
            occ_fb = self._normalize_manifest_attr(occupant.get("fallback"))
            occ_ov = self._normalize_manifest_attr(occupant.get("overlay"))
            needs_write = (props != occ_props) or (remapped_fb != occ_fb) or (remapped_ov != occ_ov)
            if needs_write:
                reuse_needs_attr_write = True
            reuse_item_targets.append((item, occupant, props, remapped_fb, remapped_ov, needs_write))
            if remapped_fb:
                expected_fallback_graph[reuse_id] = remapped_fb
            if remapped_ov:
                expected_overlay_map[reuse_id] = remapped_ov

        unchanged_attr_updates = []
        for mid, attrs in manifest_snapshot.items():
            if mid in delete_ids or mid in reused_old_ids or mid in add_ids:
                continue
            cur_props, cur_fb, cur_ov = attrs["properties"], attrs["fallback"], attrs["overlay"]
            new_fb = _remap_attr_id(cur_fb)
            new_ov = _remap_attr_id(cur_ov)
            if new_fb != cur_fb or new_ov != cur_ov:
                unchanged_attr_updates.append((mid, cur_props, new_fb, new_ov))
            if new_fb:
                expected_fallback_graph[mid] = new_fb
            if new_ov:
                expected_overlay_map[mid] = new_ov

        if (reuse_needs_attr_write or unchanged_attr_updates) and not hasattr(
            self.bk, "set_manifest_epub3_attributes"
        ):
            raise RuntimeError(
                "EPUB 3 Manifest 属性迁移失败：当前 Sigil 接口缺少 set_manifest_epub3_attributes，已中止提交。"
            )

        for mid, fb_id in expected_fallback_graph.items():
            if fb_id not in valid_manifest_ids or fb_id == mid:
                raise RuntimeError(
                    f"EPUB 3 Manifest 属性迁移失败：条目 '{mid}' 引用的 fallback ID '{fb_id}' 无效或指向自身。"
                )

        expected_mime_map = {
            mid: attrs.get("mime")
            for mid, attrs in manifest_snapshot.items()
            if mid not in delete_ids and mid not in self._session_deleted_ids
        }
        for item, _props, _fb, _ov in new_item_targets:
            resolved_m = self._resolve_item_mime(item, item["new_basename"])
            expected_mime_map[item["new_id"]] = resolved_m.strip().lower() if resolved_m else None

        for mid, ov_id in expected_overlay_map.items():
            if ov_id not in valid_manifest_ids or ov_id == mid:
                raise RuntimeError(
                    f"EPUB 3 Manifest 属性迁移失败：条目 '{mid}' 引用的 media-overlay ID '{ov_id}' 无效或指向自身。"
                )
            ov_mime = expected_mime_map.get(ov_id)
            if ov_mime != "application/smil+xml":
                raise RuntimeError(
                    f"EPUB 3 Manifest 属性迁移失败：条目 '{mid}' 引用的 media-overlay ID '{ov_id}' 目标 MIME 为 {ov_mime!r}，必须为 'application/smil+xml'。"
                )

        self._validate_fallback_acyclic(expected_fallback_graph, stage="提交前预检")

        # 开始写入 self.bk：先删除未被复用的旧条目（与新增集合完全不相交）
        self.has_modified = True
        committed_ids: List[str] = []

        for item in to_delete_items:
            self.bk.deletefile(item["id"])
            self._session_deleted_ids.add(item["id"])
            self._session_deleted_bookpaths.add(item["old_bookpath"].lower())

        # 原地复用旧路径的条目
        for item, occupant, props, remapped_fb, remapped_ov, needs_write in reuse_item_targets:
            data = self._read_staged_bytes(item)
            if not data:
                raise RuntimeError(f"未找到新图片 '{item['new_basename']}' 的有效非空字节数据")
            reuse_id = occupant["id"]
            self.bk.writefile(reuse_id, data)
            if needs_write:
                self._set_and_verify_manifest_attrs(
                    reuse_id, occupant["old_bookpath"], props, remapped_fb, remapped_ov
                )
            self.staged_href_map[item["old_href"]] = occupant["old_href"]
            self.staged_bookpath_map[item["old_bookpath"]] = occupant["old_bookpath"]
            item["data"] = None
            committed_ids.append(reuse_id)

        # 添加全新路径的新资源，优先使用 addbookpath 保留原目录结构
        is_standard = hasattr(self.bk, "epub_is_standard") and self.bk.epub_is_standard()
        default_img_folder = ""
        if is_standard and hasattr(self.bk, "group_to_folders"):
            try:
                img_folders = self.bk.group_to_folders("Images")
                if img_folders:
                    default_img_folder = canonical_epub_path(img_folders[0])
            except Exception:
                pass

        for item, props, remapped_fb, remapped_ov in new_item_targets:
            data = self._read_staged_bytes(item)
            if not data:
                raise RuntimeError(f"未找到新图片 '{item['new_basename']}' 的有效非空字节数据")
            mime_type = self._resolve_item_mime(item, item["new_basename"])
            new_id = item["new_id"]
            item_dir = posixpath.dirname(canonical_epub_path(item["new_bookpath"]))

            has_addbookpath = hasattr(self.bk, "addbookpath")
            use_addfile = hasattr(self.bk, "addfile") and (
                not has_addbookpath
                or (
                    is_standard
                    and bool(default_img_folder)
                    and item_dir == default_img_folder
                    and bool(props or remapped_fb or remapped_ov)
                    and not hasattr(self.bk, "set_manifest_epub3_attributes")
                )
            )

            if use_addfile:
                kwargs: Dict[str, Any] = {"mime": mime_type} if mime_type else {}
                try:
                    sig_params = inspect.signature(self.bk.addfile).parameters
                    if props and "properties" in sig_params:
                        kwargs["properties"] = props
                    if remapped_fb and "fallback" in sig_params:
                        kwargs["fallback"] = remapped_fb
                    if remapped_ov and "overlay" in sig_params:
                        kwargs["overlay"] = remapped_ov
                except (TypeError, ValueError):
                    pass
                self.bk.addfile(new_id, item["new_basename"], data, **kwargs)
            else:
                kwargs = {"mime": mime_type} if mime_type else {}
                try:
                    sig_params = inspect.signature(self.bk.addbookpath).parameters
                    if props and "properties" in sig_params:
                        kwargs["properties"] = props
                    if remapped_fb and "fallback" in sig_params:
                        kwargs["fallback"] = remapped_fb
                    if remapped_ov and "overlay" in sig_params:
                        kwargs["overlay"] = remapped_ov
                except (TypeError, ValueError):
                    pass
                self.bk.addbookpath(new_id, item["new_bookpath"], data, **kwargs)

            # 若关键 EPUB 3 属性未随 addbookpath/addfile 写入，立即回写并读回校验
            if props or remapped_fb or remapped_ov:
                cur_p = self._normalize_manifest_attr(self.bk.id_to_properties(new_id)) if hasattr(self.bk, "id_to_properties") else None
                cur_f = self._normalize_manifest_attr(self.bk.id_to_fallback(new_id)) if hasattr(self.bk, "id_to_fallback") else None
                cur_o = self._normalize_manifest_attr(self.bk.id_to_overlay(new_id)) if hasattr(self.bk, "id_to_overlay") else None
                if cur_p != props or cur_f != remapped_fb or cur_o != remapped_ov:
                    self._set_and_verify_manifest_attrs(
                        new_id, item["new_bookpath"], props, remapped_fb, remapped_ov
                    )

            # 以 Sigil 实际注册后的 href / bookpath 为准回填映射
            try:
                actual_href = self.bk.id_to_href(new_id)
                if actual_href:
                    self.staged_href_map[item["old_href"]] = canonical_epub_path(actual_href)
            except Exception:
                pass
            if hasattr(self.bk, "id_to_bookpath"):
                try:
                    actual_bp = self.bk.id_to_bookpath(new_id)
                    if actual_bp:
                        self.staged_bookpath_map[item["old_bookpath"]] = canonical_epub_path(actual_bp)
                except Exception:
                    pass

            item["data"] = None
            committed_ids.append(new_id)

        for mid, cur_props, new_fb, new_ov in unchanged_attr_updates:
            self._set_and_verify_manifest_attrs(mid, mid, cur_props, new_fb, new_ov)

        self._verify_final_manifest_integrity()

        if self.staged_href_map:
            self._update_all_references()

        return committed_ids

    def _update_all_references(self) -> None:
        """词法级更新全书 XHTML / SVG / CSS 图片路径引用与 OPF 封面元数据。"""
        href_map_lower: Dict[str, Optional[str]] = {}
        for k, v in self.staged_href_map.items():
            kl = k.lower()
            href_map_lower[kl] = None if kl in href_map_lower else v

        bookpath_map_lower: Dict[str, Optional[str]] = {}
        for k, v in self.staged_bookpath_map.items():
            kl = k.lower()
            bookpath_map_lower[kl] = None if kl in bookpath_map_lower else v

        def _lookup_href(norm_p: str) -> Optional[str]:
            res = self.staged_href_map.get(norm_p)
            if res is not None:
                return res
            res = href_map_lower.get(norm_p.lower())
            if res is not None:
                return res
            if norm_p.startswith("../"):
                trimmed = norm_p
                while trimmed.startswith("../"):
                    trimmed = trimmed[3:]
                res = self.staged_href_map.get(trimmed)
                if res is not None:
                    return res
                return href_map_lower.get(trimmed.lower())
            return None

        def _lookup_bookpath(norm_p: str) -> Optional[str]:
            res = self.staged_bookpath_map.get(norm_p)
            if res is not None:
                return res
            return bookpath_map_lower.get(norm_p.lower())

        def _resolve_new_url(
            raw_url: str, current_file_href: str, is_css: bool = False
        ) -> str:
            is_root_abs = raw_url.strip().startswith("/")
            _, raw_extra_suffix = split_url_suffix(raw_url)
            norm_path, _ = normalize_epub_path(current_file_href, raw_url, is_css=is_css)
            if not norm_path:
                return raw_url
            if is_root_abs:
                new_bp = _lookup_bookpath(norm_path)
                if new_bp:
                    return "/" + quote(new_bp, safe="/") + raw_extra_suffix
                new_h = _lookup_href(norm_path)
                if new_h:
                    return "/" + quote(new_h, safe="/") + raw_extra_suffix
                return raw_url
            new_href = _lookup_href(norm_path)
            if new_href:
                new_rel_path = get_relative_epub_path(current_file_href, new_href)
                return quote(new_rel_path, safe="/") + raw_extra_suffix
            return raw_url

        def _rewrite_srcset_val(srcset_val: str, current_file_href: str) -> str:
            parsed = parse_srcset_candidates(srcset_val)
            if not parsed:
                return srcset_val
            new_candidates = []
            for raw_url, desc in parsed:
                updated_url = _resolve_new_url(raw_url, current_file_href)
                new_candidates.append(f"{updated_url} {desc}" if desc else updated_url)
            return ", ".join(new_candidates)

        def _rewrite_tag_refs(tag_text: str, current_file_href: str) -> str:
            is_ref_tag = bool(_RE_REF_TAG.match(tag_text))

            def _attr_transform(
                attr_name: str, attr_val: str, _quote_ch: Optional[str]
            ) -> str:
                if not attr_val:
                    return attr_val
                attr_low = attr_name.lower()
                if is_ref_tag:
                    if _RE_IMG_REF_ATTR_NAME.match(attr_name):
                        return _resolve_new_url(attr_val, current_file_href)
                    if attr_low == "srcset":
                        return _rewrite_srcset_val(attr_val, current_file_href)
                if attr_low == "style" or attr_low in _SVG_URL_ATTR_NAMES:
                    return rewrite_css_urls(
                        attr_val,
                        lambda u: _resolve_new_url(u, current_file_href, is_css=True),
                        allow_xml_entities=True,
                    )
                return attr_val

            return rewrite_tag_attributes(tag_text, _attr_transform)

        def _html_token_replacer(match: re.Match, current_file_href: str) -> str:
            if match.group("style") is not None:
                style_open = match.group("style")
                style_body = match.group("style_body")
                style_end = match.group("style_end")
                allow_entities = "<![CDATA[" not in style_body
                new_body = rewrite_css_urls(
                    style_body,
                    lambda u: _resolve_new_url(u, current_file_href, is_css=True),
                    allow_xml_entities=allow_entities,
                )
                return f"{style_open}{new_body}{style_end}"
            if match.group("tag") is not None:
                return _rewrite_tag_refs(match.group("tag"), current_file_href)
            return match.group(0)

        html_svg_items = (
            self._cached_html_contents
            if self._cached_html_contents is not None
            else self._get_html_and_svg_contents(strict=True)
        )
        for file_id, file_href, text, is_bytes in html_svg_items:
            new_text = _RE_HTML_TOKEN.sub(
                lambda m, h=file_href: _html_token_replacer(m, h), text
            )
            if new_text != text:
                new_text = update_xml_encoding_header(new_text, "utf-8")
                self.bk.writefile(file_id, new_text.encode("utf-8") if is_bytes else new_text)
                self.updated_xhtml_count += 1

        css_items = (
            self._cached_css_contents
            if self._cached_css_contents is not None
            else self._get_css_contents(strict=True)
        )
        for css_id, css_href, text, is_bytes in css_items:
            if not text:
                continue
            new_text = rewrite_css_urls(
                text, lambda u, h=css_href: _resolve_new_url(u, h, is_css=True)
            )
            if new_text != text:
                new_text = update_css_charset_header(new_text, "utf-8")
                self.bk.writefile(css_id, new_text.encode("utf-8") if is_bytes else new_text)
                self.updated_css_count += 1

        if self.staged_id_map and hasattr(self.bk, "getmetadataxml") and hasattr(self.bk, "setmetadataxml"):
            metadata = self.bk.getmetadataxml()
            if metadata:
                def _meta_token_replacer(m: re.Match) -> str:
                    if m.group("comment") is not None:
                        return m.group(0)
                    tag = m.group(0)
                    attrs = {k.lower(): v for k, v, _, _, _ in iter_tag_attributes(tag)}
                    if attrs.get("name", "").strip().lower() != "cover":
                        return tag

                    def _meta_attr_transform(
                        attr_name: str, attr_val: str, _quote_ch: Optional[str]
                    ) -> str:
                        if attr_name.lower() == "content":
                            stripped_val = attr_val.strip()
                            if stripped_val in self.staged_id_map:
                                return self.staged_id_map[stripped_val]
                        return attr_val

                    return rewrite_tag_attributes(tag, _meta_attr_transform)

                new_metadata = _RE_META_TOKEN.sub(_meta_token_replacer, metadata)
                if new_metadata != metadata:
                    self.bk.setmetadataxml(new_metadata)
                    self.updated_cover_meta = True


# ==========================================
# 7. 可视化配置单编辑器 GUI
# ==========================================
class ConfigEditorDialog(tk.Toplevel):
    """Watermarker-Air 配置单图形编辑窗口，支持校验与保存后热重载。"""

    def __init__(
        self,
        parent: tk.Misc,
        config_path: Path,
        bk: Any = None,
        on_saved: Optional[Callable[[SigilWatermarker], None]] = None,
    ) -> None:
        super().__init__(parent)
        self.config_path = config_path
        self.bk = bk
        self.on_saved = on_saved
        self.saved_engine: Optional[SigilWatermarker] = None

        self.title(tr("cfg_dlg_title"))
        self.geometry("580x510")
        self.minsize(540, 480)
        self.transient(parent)
        self.grab_set()

        self._raw_data = self._load_initial_data()
        self._build_ui()
        self._center_window()

    def _load_initial_data(self) -> Dict[str, Any]:
        try:
            return SigilWatermarker.load_raw_config(self.config_path, bk=self.bk)
        except Exception:
            return copy.deepcopy(SigilWatermarker.DEFAULT_CONFIG)

    def _center_window(self) -> None:
        self.update_idletasks()
        w = self.winfo_width() or 580
        h = self.winfo_height() or 510
        x = max(0, (self.winfo_screenwidth() - w) // 2)
        y = max(0, (self.winfo_screenheight() - h) // 2)
        self.geometry(f"+{x}+{y}")

    @staticmethod
    def _parse_list_text(raw_text: str) -> List[str]:
        items: List[str] = []
        for token in re.split(r"[,，\r\n]+", raw_text):
            cleaned = token.strip()
            if cleaned:
                items.append(cleaned)
        return items

    def _build_ui(self) -> None:
        os_font, _ = get_platform_fonts()
        data = self._raw_data
        proc = data.get("process") or {}
        wm = data.get("watermark") or {}
        flt = data.get("filter") or {}

        container = ttk.Frame(self, padding=14)
        container.pack(fill=tk.BOTH, expand=True)

        notebook = ttk.Notebook(container)
        notebook.pack(fill=tk.BOTH, expand=True)

        # --- Tab 1: 基础与输出 ---
        tab_basic = ttk.Frame(notebook, padding=14)
        notebook.add(tab_basic, text=tr("tab_basic"))
        tab_basic.columnconfigure(1, weight=1)

        ttk.Label(tab_basic, text=tr("lbl_threads")).grid(
            row=0, column=0, sticky=tk.W, pady=6, padx=(0, 12)
        )
        self.var_threads = tk.IntVar(value=int(data.get("threads", 4)))
        ttk.Spinbox(
            tab_basic, from_=1, to=32, textvariable=self.var_threads, width=10
        ).grid(row=0, column=1, sticky=tk.W, pady=6)

        ttk.Label(tab_basic, text=tr("lbl_output_fmt")).grid(
            row=1, column=0, sticky=tk.W, pady=6, padx=(0, 12)
        )
        self.var_out_fmt = tk.StringVar(
            value=str(proc.get("output_format", "keep")).lower()
        )
        ttk.Combobox(
            tab_basic,
            textvariable=self.var_out_fmt,
            values=("keep", "webp", "jpeg", "png"),
            state="readonly",
            width=14,
        ).grid(row=1, column=1, sticky=tk.W, pady=6)

        ttk.Label(
            tab_basic,
            text=tr("lbl_output_fmt_hint"),
            foreground="#666666",
            wraplength=360,
        ).grid(row=2, column=0, columnspan=2, sticky=tk.W, pady=(0, 8))

        ttk.Label(tab_basic, text=tr("lbl_quality")).grid(
            row=3, column=0, sticky=tk.W, pady=6, padx=(0, 12)
        )
        self.var_quality = tk.IntVar(value=int(proc.get("quality", 95)))
        ttk.Spinbox(
            tab_basic, from_=1, to=100, textvariable=self.var_quality, width=10
        ).grid(row=3, column=1, sticky=tk.W, pady=6)

        ttk.Label(tab_basic, text=tr("lbl_target_fmts")).grid(
            row=4, column=0, sticky=tk.NW, pady=8, padx=(0, 12)
        )
        fmt_frame = ttk.Frame(tab_basic)
        fmt_frame.grid(row=4, column=1, sticky=tk.W, pady=8)
        existing_targets = {
            str(x).lower().lstrip(".")
            for x in (proc.get("target_formats") or ["jpg", "jpeg", "png", "webp"])
        }
        self.target_fmt_vars: Dict[str, tk.BooleanVar] = {}
        for idx, ext in enumerate(("jpg", "jpeg", "png", "webp")):
            var = tk.BooleanVar(value=ext in existing_targets)
            self.target_fmt_vars[ext] = var
            ttk.Checkbutton(fmt_frame, text=ext.upper(), variable=var).grid(
                row=0, column=idx, padx=(0, 12)
            )

        # --- Tab 2: 水印样式 ---
        tab_wm = ttk.Frame(notebook, padding=14)
        notebook.add(tab_wm, text=tr("tab_watermark"))
        tab_wm.columnconfigure(1, weight=1)

        ttk.Label(tab_wm, text=tr("lbl_wm_path")).grid(
            row=0, column=0, sticky=tk.W, pady=6, padx=(0, 10)
        )
        wm_file_frame = ttk.Frame(tab_wm)
        wm_file_frame.grid(row=0, column=1, sticky=tk.EW, pady=6)
        wm_file_frame.columnconfigure(0, weight=1)

        self.var_wm_file = tk.StringVar(
            value=str(wm.get("image_filename", "watermark.png"))
        )
        ttk.Entry(wm_file_frame, textvariable=self.var_wm_file).grid(
            row=0, column=0, sticky=tk.EW, padx=(0, 6)
        )
        ttk.Button(wm_file_frame, text=tr("btn_browse"), command=self._browse_watermark).grid(
            row=0, column=1
        )

        wm_w = wm.get("width") or {}
        ttk.Label(tab_wm, text=tr("lbl_wm_width")).grid(
            row=1, column=0, sticky=tk.W, pady=6, padx=(0, 10)
        )
        w_frame = ttk.Frame(tab_wm)
        w_frame.grid(row=1, column=1, sticky=tk.W, pady=6)
        self.var_wm_width = tk.IntVar(value=int(wm_w.get("width_value", 10)))
        self.var_wm_width_unit = tk.StringVar(
            value=str(wm_w.get("unit_is_px_or_percent", "percent"))
        )
        ttk.Spinbox(
            w_frame, from_=1, to=10000, textvariable=self.var_wm_width, width=8
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Combobox(
            w_frame,
            textvariable=self.var_wm_width_unit,
            values=("percent", "px"),
            state="readonly",
            width=9,
        ).pack(side=tk.LEFT)

        wm_x = wm.get("x_margin") or {}
        ttk.Label(tab_wm, text=tr("lbl_x_margin")).grid(
            row=2, column=0, sticky=tk.W, pady=6, padx=(0, 10)
        )
        x_frame = ttk.Frame(tab_wm)
        x_frame.grid(row=2, column=1, sticky=tk.W, pady=6)
        self.var_x_begin = tk.StringVar(
            value=str(wm_x.get("begin_from_left_or_right", "right"))
        )
        self.var_x_val = tk.IntVar(value=int(wm_x.get("margin_value", 5)))
        self.var_x_unit = tk.StringVar(
            value=str(wm_x.get("unit_is_px_or_percent", "percent"))
        )
        ttk.Combobox(
            x_frame,
            textvariable=self.var_x_begin,
            values=("right", "left"),
            state="readonly",
            width=7,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Spinbox(
            x_frame, from_=0, to=10000, textvariable=self.var_x_val, width=8
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Combobox(
            x_frame,
            textvariable=self.var_x_unit,
            values=("percent", "px"),
            state="readonly",
            width=9,
        ).pack(side=tk.LEFT)

        wm_y = wm.get("y_margin") or {}
        ttk.Label(tab_wm, text=tr("lbl_y_margin")).grid(
            row=3, column=0, sticky=tk.W, pady=6, padx=(0, 10)
        )
        y_frame = ttk.Frame(tab_wm)
        y_frame.grid(row=3, column=1, sticky=tk.W, pady=6)
        self.var_y_begin = tk.StringVar(
            value=str(wm_y.get("begin_from_top_or_bottom", "bottom"))
        )
        self.var_y_val = tk.IntVar(value=int(wm_y.get("margin_value", 5)))
        self.var_y_unit = tk.StringVar(
            value=str(wm_y.get("unit_is_px_or_percent", "percent"))
        )
        ttk.Combobox(
            y_frame,
            textvariable=self.var_y_begin,
            values=("bottom", "top"),
            state="readonly",
            width=7,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Spinbox(
            y_frame, from_=0, to=10000, textvariable=self.var_y_val, width=8
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Combobox(
            y_frame,
            textvariable=self.var_y_unit,
            values=("percent", "px"),
            state="readonly",
            width=9,
        ).pack(side=tk.LEFT)

        ttk.Label(tab_wm, text=tr("lbl_opacity")).grid(
            row=4, column=0, sticky=tk.W, pady=6, padx=(0, 10)
        )
        self.var_opacity = tk.DoubleVar(value=float(wm.get("opacity", 0.5)))
        ttk.Spinbox(
            tab_wm,
            from_=0.0,
            to=1.0,
            increment=0.05,
            textvariable=self.var_opacity,
            width=10,
        ).grid(row=4, column=1, sticky=tk.W, pady=6)

        ttk.Label(tab_wm, text=tr("lbl_rotation")).grid(
            row=5, column=0, sticky=tk.W, pady=6, padx=(0, 10)
        )
        self.var_rotation = tk.DoubleVar(value=float(wm.get("rotation", 0)))
        ttk.Spinbox(
            tab_wm,
            from_=-360.0,
            to=360.0,
            increment=5.0,
            textvariable=self.var_rotation,
            width=10,
        ).grid(row=5, column=1, sticky=tk.W, pady=6)

        # --- Tab 3: 黑名单过滤 ---
        tab_filter = ttk.Frame(notebook, padding=14)
        notebook.add(tab_filter, text=tr("tab_filter"))
        tab_filter.columnconfigure(1, weight=1)

        ttk.Label(
            tab_filter,
            text=tr("lbl_filter_hint"),
            foreground="#666666",
            font=(os_font, 9),
        ).grid(row=0, column=0, columnspan=2, sticky=tk.W, pady=(0, 6))

        self.txt_ex_html = self._add_filter_box(
            tab_filter, 1, tr("lbl_ex_html"), flt.get("exclude_html") or []
        )
        self.txt_ex_imgs = self._add_filter_box(
            tab_filter, 2, tr("lbl_ex_imgs"), flt.get("exclude_images") or []
        )
        self.txt_ex_cls = self._add_filter_box(
            tab_filter, 3, tr("lbl_ex_cls"), flt.get("exclude_classes") or []
        )
        self.txt_ex_tags = self._add_filter_box(
            tab_filter, 4, tr("lbl_ex_tags"), flt.get("exclude_tags") or []
        )

        # --- 底部按钮栏 ---
        btn_bar = ttk.Frame(container)
        btn_bar.pack(fill=tk.X, pady=(12, 0))

        ttk.Button(
            btn_bar,
            text=tr("btn_open_json"),
            command=self._open_config_externally,
        ).pack(side=tk.LEFT)

        ttk.Button(
            btn_bar,
            text=tr("btn_save_apply"),
            style="Primary.TButton",
            command=self._save_and_apply,
        ).pack(side=tk.RIGHT)

        ttk.Button(btn_bar, text=tr("btn_cancel"), command=self.destroy).pack(
            side=tk.RIGHT, padx=(0, 8)
        )

    def _add_filter_box(
        self, parent: ttk.Frame, row: int, label_text: str, values: Iterable[Any]
    ) -> tk.Text:
        ttk.Label(parent, text=label_text).grid(
            row=row, column=0, sticky=tk.NW, pady=5, padx=(0, 10)
        )
        text_widget = tk.Text(parent, height=3, width=36, wrap=tk.WORD)
        text_widget.insert("1.0", ", ".join(str(v) for v in values))
        text_widget.grid(row=row, column=1, sticky=tk.EW, pady=5)
        return text_widget

    def _browse_watermark(self) -> None:
        chosen = filedialog.askopenfilename(
            parent=self,
            title=tr("dlg_select_wm"),
            initialdir=str(_PLUGIN_DIR),
            filetypes=[
                (tr("ft_supported_wm"), "*.png *.svg *.webp *.jpg *.jpeg"),
                (tr("ft_all_files"), "*.*"),
            ],
        )
        if not chosen:
            return
        chosen_path = Path(chosen).resolve()
        try:
            rel_path = chosen_path.relative_to(_PLUGIN_DIR)
            self.var_wm_file.set(rel_path.as_posix())
        except ValueError:
            self.var_wm_file.set(str(chosen_path))

    def _open_config_externally(self) -> None:
        try:
            SigilWatermarker.ensure_default_config(self.config_path, bk=self.bk)
            open_file_externally(self.config_path)
        except Exception as exc:
            messagebox.showerror(tr("title_error"), tr("err_open_cfg", exc=exc), parent=self)

    def _collect_config_dict(self) -> Dict[str, Any]:
        target_formats = [
            ext for ext, var in self.target_fmt_vars.items() if var.get()
        ]
        if not target_formats:
            raise ValueError(tr("err_no_target_fmt"))

        wm_file = self.var_wm_file.get().strip()
        if not wm_file:
            raise ValueError(tr("err_empty_wm_path"))

        return {
            "threads": max(1, min(int(self.var_threads.get()), 32)),
            "filter": {
                "exclude_html": self._parse_list_text(
                    self.txt_ex_html.get("1.0", tk.END)
                ),
                "exclude_images": self._parse_list_text(
                    self.txt_ex_imgs.get("1.0", tk.END)
                ),
                "exclude_classes": self._parse_list_text(
                    self.txt_ex_cls.get("1.0", tk.END)
                ),
                "exclude_tags": self._parse_list_text(
                    self.txt_ex_tags.get("1.0", tk.END)
                ),
            },
            "process": {
                "target_formats": target_formats,
                "output_format": self.var_out_fmt.get().strip().lower(),
                "quality": max(1, min(int(self.var_quality.get()), 100)),
            },
            "watermark": {
                "image_filename": wm_file,
                "width": {
                    "unit_is_px_or_percent": self.var_wm_width_unit.get(),
                    "width_value": max(1, int(self.var_wm_width.get())),
                },
                "x_margin": {
                    "begin_from_left_or_right": self.var_x_begin.get(),
                    "unit_is_px_or_percent": self.var_x_unit.get(),
                    "margin_value": int(self.var_x_val.get()),
                },
                "y_margin": {
                    "begin_from_top_or_bottom": self.var_y_begin.get(),
                    "unit_is_px_or_percent": self.var_y_unit.get(),
                    "margin_value": int(self.var_y_val.get()),
                },
                "opacity": round(
                    max(0.0, min(float(self.var_opacity.get()), 1.0)), 3
                ),
                "rotation": float(self.var_rotation.get()),
            },
        }

    def _save_and_apply(self) -> None:
        previous_data: Optional[Dict[str, Any]] = None
        if self.config_path.exists():
            try:
                previous_data = SigilWatermarker.load_raw_config(
                    self.config_path, bk=self.bk
                )
            except Exception:
                previous_data = None
        try:
            new_data = self._collect_config_dict()
            SigilWatermarker.validate_config_dict(new_data)
            SigilWatermarker.save_raw_config(self.config_path, new_data, bk=self.bk)
            new_engine = SigilWatermarker(self.config_path, bk=self.bk)
        except ResvgDependencyError as exc:
            if previous_data is not None:
                try:
                    SigilWatermarker.save_raw_config(
                        self.config_path, previous_data, bk=self.bk
                    )
                except Exception:
                    pass
            _show_dependency_guide(
                str(exc),
                packages=["resvg-py"],
                title=tr("dep_resvg_title"),
                headline=tr("dep_resvg_headline_selected"),
                blocking=True,
                parent=self,
            )
            return
        except Exception as exc:
            if previous_data is not None:
                try:
                    SigilWatermarker.save_raw_config(
                        self.config_path, previous_data, bk=self.bk
                    )
                except Exception:
                    pass
            messagebox.showerror(tr("title_invalid_cfg"), str(exc), parent=self)
            return

        self.saved_engine = new_engine
        if self.on_saved is not None:
            self.on_saved(new_engine)
        messagebox.showinfo(tr("title_saved"), tr("msg_saved"), parent=self)
        self.destroy()


# ==========================================
# 8. UI 交互与非阻塞异步流调度引擎
# ==========================================
class WatermarkApp:
    """Watermarker-Air 主窗口与事务安全批量任务调度器。"""

    _POLL_INTERVAL_MS = 25
    _UI_THROTTLE_SEC = 0.08
    _SCAN_CHUNK_SIZE = 10
    _MAX_INFLIGHT_RAW_BYTES = 64 * 1024 * 1024
    _MAX_INFLIGHT_ESTIMATED_BYTES = 256 * 1024 * 1024

    def __init__(
        self,
        root: tk.Tk,
        bk: Any,
        config: Optional[SigilWatermarker],
        config_path: Path,
        text_items: List[Tuple[str, str]],
        startup_wm_error: Optional[str] = None,
    ) -> None:
        self.root = root
        self.bk = bk
        self.wm: Optional[SigilWatermarker] = config
        self.config_path = config_path
        self.text_iter = text_items
        self._startup_wm_error: Optional[str] = startup_wm_error
        self.committer = EpubResourceCommitter(bk)

        self.phase = 1
        self._is_running = False
        self._cancel_requested = False
        self._after_job: Optional[str] = None
        self._scan_after_job: Optional[str] = None
        self._scan_state: Optional[Dict[str, Any]] = None
        self._imagequant_notice_shown = False
        self.executor: Optional[ThreadPoolExecutor] = None
        self.active_future_mem: Dict[Future, Tuple[int, int]] = {}
        self._inflight_raw_bytes = 0
        self._inflight_est_bytes = 0
        self.fatal_error = False
        self.discard_changes = False

        self.img_href_map: Dict[str, str] = {}
        self.all_image_map: Dict[str, str] = {}
        self.image_list: List[Tuple[str, str]] = []
        self.id_to_href_map: Dict[str, str] = {}

        self.phase1_skipped_ids: Set[str] = set()
        self.success_ids: List[str] = []
        self.skipped_image_ids: Set[str] = set()
        self.animated_skipped_reasons: Dict[str, str] = {}
        self.color_profile_warnings: Dict[str, str] = {}
        self.error_details: List[str] = []
        self.final_process_queue: Deque[str] = deque()
        self.result_queue: Any = queue.Queue()
        self.active_futures: Dict[Future, str] = {}
        self.total_tasks = 0
        self.completed_tasks = 0
        self.last_update_time = 0.0

        self._init_data()
        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _init_data(self) -> None:
        for html_id, href in self.text_iter:
            self.id_to_href_map[html_id] = canonical_epub_path(href)

        for img_info in self.bk.image_iter():
            img_id, raw_href = img_info[0], img_info[1] or ""
            norm_href = canonical_epub_path(raw_href)
            self.image_list.append((img_id, norm_href))
            self.id_to_href_map[img_id] = norm_href
            if norm_href:
                self.img_href_map[norm_href] = img_id
                self.img_href_map[norm_href.lower()] = img_id
            basename = normalize_href_basename(norm_href)
            if basename:
                self.all_image_map[basename] = img_id

    def _get_href(self, item_id: str) -> str:
        href = self.id_to_href_map.get(item_id)
        if href is None:
            href = canonical_epub_path(self.bk.id_to_href(item_id) or "")
            self.id_to_href_map[item_id] = href
        return href

    def _build_ui(self) -> None:
        self.root.title(f"Watermarker-Air {APP_VERSION}")
        self.root.geometry("620x610")
        self.root.minsize(580, 560)
        try:
            self.root.eval("tk::PlaceWindow . center")
        except tk.TclError:
            pass

        style = ttk.Style()
        os_font, code_font = get_platform_fonts()

        style.configure(".", font=(os_font, 10))
        style.configure("Treeview", rowheight=28, font=(code_font, 10))
        style.configure("Treeview.Heading", font=(os_font, 10, "bold"))
        style.configure("Primary.TButton", font=(os_font, 10, "bold"), padding=(15, 6))
        style.configure("Secondary.TButton", font=(os_font, 10), padding=(10, 4))
        style.configure("TCheckbutton", font=(os_font, 10))

        main_frame = ttk.Frame(self.root, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        header_frame = ttk.Frame(main_frame)
        header_frame.pack(fill=tk.X, pady=(0, 10))

        self.lbl_title = ttk.Label(
            header_frame,
            text=tr("lbl_select_chapters"),
            font=(os_font, 13, "bold"),
        )
        self.lbl_title.pack(anchor=tk.W, pady=(0, 4))

        self.lbl_hint = ttk.Label(
            header_frame,
            text=tr("lbl_select_chapters_hint"),
            foreground="#666666",
        )
        self.lbl_hint.pack(anchor=tk.W)

        list_frame = ttk.Frame(main_frame)
        list_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        list_frame.rowconfigure(0, weight=1)
        list_frame.columnconfigure(0, weight=1)

        self.tree = ttk.Treeview(
            list_frame,
            columns=("Data1", "Data2"),
            show="headings",
            selectmode="extended",
        )
        self.tree.column("#0", width=0, stretch=tk.NO)
        self.tree.column("Data1", anchor=tk.W, width=280, minwidth=150, stretch=tk.YES)
        self.tree.column("Data2", anchor=tk.W, width=300, minwidth=150, stretch=tk.YES)
        self.tree.heading("Data1", text=tr("col_id"))
        self.tree.heading("Data2", text=tr("col_href"))

        scroll_bar = ttk.Scrollbar(
            list_frame, orient=tk.VERTICAL, command=self.tree.yview
        )
        self.tree.configure(yscrollcommand=scroll_bar.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        scroll_bar.grid(row=0, column=1, sticky="ns")

        for index, (data1, data2) in enumerate(self.text_iter):
            item_id = self.tree.insert(
                parent="", index=tk.END, iid=f"html_{index}", values=(data1, data2)
            )
            self.tree.selection_add(item_id)

        self.root.bind("<Control-a>", self._select_all)
        self.root.bind("<Command-a>", self._select_all)
        self.root.bind("<Return>", self._on_return_key)

        self.action_frame = ttk.Frame(main_frame)
        self.action_frame.pack(fill=tk.X, pady=(10, 5))

        left_controls = ttk.Frame(self.action_frame)
        left_controls.pack(side=tk.LEFT, fill=tk.Y)

        self.btn_open_config = ttk.Button(
            left_controls,
            text=tr("btn_open_config"),
            style="Secondary.TButton",
            command=self.open_config_file,
        )
        self.btn_open_config.pack(side=tk.LEFT)

        right_controls = ttk.Frame(self.action_frame)
        right_controls.pack(side=tk.RIGHT, fill=tk.Y)

        self.btn_main = ttk.Button(
            right_controls,
            text=tr("btn_scan_process"),
            style="Primary.TButton",
            command=self.run_action,
        )
        self.btn_main.pack(side=tk.RIGHT)

        self.secondary_confirm_var = tk.BooleanVar(value=False)
        self.chk_confirm = ttk.Checkbutton(
            right_controls,
            text=tr("chk_secondary_confirm"),
            style="TCheckbutton",
            variable=self.secondary_confirm_var,
        )
        self.chk_confirm.pack(side=tk.RIGHT, padx=(0, 15))

        status_frame = ttk.Frame(main_frame)
        status_frame.pack(fill=tk.X, pady=(10, 0))

        self.lbl_status = ttk.Label(
            status_frame,
            text="",
            foreground="#666666",
        )
        self.lbl_status.pack(anchor=tk.W, pady=(0, 4))

        self.progress = ttk.Progressbar(status_frame, mode="determinate")
        self.progress.pack(side=tk.TOP, fill=tk.X)

        self._refresh_ready_state()

    def _select_all(self, _event: Any = None) -> str:
        if not self._is_running:
            self.tree.selection_set(self.tree.get_children())
        return "break"

    def _on_return_key(self, _event: Any = None) -> str:
        if not self._is_running and self._can_start_processing():
            self.run_action()
        return "break"

    def _on_close(self) -> None:
        """若处理进行中关闭窗口，提示并放弃全部修改，防止部分提交破坏电子书。"""
        if self._is_running:
            confirm = messagebox.askyesno(
                tr("title_in_progress"),
                tr("msg_confirm_close"),
                parent=self.root,
            )
            if not confirm:
                return
            self.discard_changes = True

        self._cancel_requested = True
        if self._after_job is not None:
            try:
                self.root.after_cancel(self._after_job)
            except tk.TclError:
                pass
            self._after_job = None

        if self._scan_after_job is not None:
            try:
                self.root.after_cancel(self._scan_after_job)
            except tk.TclError:
                pass
            self._scan_after_job = None
        self._scan_state = None

        self.final_process_queue.clear()
        if self.executor is not None:
            for future in list(self.active_futures):
                future.cancel()
            try:
                self.executor.shutdown(wait=False, cancel_futures=True)
            except TypeError:
                self.executor.shutdown(wait=False)
            self.executor = None

        self.committer.cleanup()
        self.root.destroy()

    def _can_start_processing(self) -> bool:
        """判断当前是否具备执行批量水印处理的条件（需存在图片、章节且水印引擎已就绪）。"""
        return bool(self.wm is not None and self.image_list and self.text_iter)

    def _get_disabled_reason(self) -> Optional[str]:
        if not self.image_list:
            return tr("reason_no_images")
        if not self.text_iter:
            return tr("reason_no_chapters")
        if self.wm is None:
            brief = (self._startup_wm_error or tr("reason_wm_not_ready_default")).splitlines()[0]
            return tr("reason_wm_not_ready", brief=brief)
        return None

    def _refresh_ready_state(self, prefix: Optional[str] = None) -> None:
        reason = self._get_disabled_reason()
        if reason is not None:
            status_text = f"{prefix}；{reason}" if prefix else reason
            self.lbl_status.config(text=status_text, foreground="#b45309")
        else:
            assert self.wm is not None
            base_msg = (
                tr("status_ready_prefix", prefix=prefix, fmt=self.wm.output_format)
                if prefix
                else tr("status_ready", fmt=self.wm.output_format)
            )
            self.lbl_status.config(text=base_msg, foreground="#666666")
        self._set_ui_state(tk.NORMAL)

    def _on_config_reloaded(self, new_engine: SigilWatermarker) -> None:
        self.wm = new_engine
        self._startup_wm_error = None
        self._imagequant_notice_shown = False
        self._refresh_ready_state(prefix=tr("prefix_cfg_reloaded"))

    def open_config_file(self) -> None:
        if self._is_running:
            return
        ConfigEditorDialog(
            self.root, self.config_path, bk=self.bk, on_saved=self._on_config_reloaded
        )

    def _set_ui_state(self, state: str) -> None:
        can_run = self._can_start_processing()
        if state == tk.DISABLED:
            btn_text = tr("btn_processing")
            main_state = tk.DISABLED
        elif not can_run:
            btn_text = tr("btn_no_images") if not self.image_list else tr("btn_unavailable")
            main_state = tk.DISABLED
        else:
            btn_text = tr("btn_confirm_run") if self.phase == 2 else tr("btn_scan_process")
            main_state = tk.NORMAL

        self.btn_main.config(state=main_state, text=btn_text)
        self.tree.config(selectmode="none" if state == tk.DISABLED else "extended")

        chk_state = (
            tk.NORMAL
            if (main_state == tk.NORMAL and self.phase == 1)
            else tk.DISABLED
        )
        self.chk_confirm.config(state=chk_state)
        self.btn_open_config.config(state=state)
        self.root.update_idletasks()

    def _worker_task(self, uid: str, img_data: bytes, source_ext: str) -> None:
        if self._cancel_requested:
            return
        try:
            warnings_out: List[str] = []
            result = self.wm.process_image_bytes(
                img_data, source_ext=source_ext, warnings_out=warnings_out
            )
            self.result_queue.put((uid, "ok", (result, warnings_out)))
        except AnimatedImageSkipped as anim_exc:
            self.result_queue.put((uid, "skipped_animated", str(anim_exc)))
        except Exception as exc:
            self.result_queue.put((uid, "error", exc))

    def _estimate_image_memory_bytes(self, img_data: bytes) -> int:
        """仅解析图片头估算解码后工作集内存（字节），用于并发内存背压控制。"""
        raw_len = len(img_data)
        try:
            with BytesIO(img_data) as bio, self.wm._Image.open(bio) as probe:
                w, h = probe.size
                # 估算 RGBA 解码缓冲 + 合成/副本峰值工作集
                return max(raw_len * 4, int(w) * int(h) * 8)
        except Exception:
            return raw_len * 8

    def _fill_executor(self) -> None:
        if self._cancel_requested or self.executor is None:
            return

        target_active = self.wm.threads * 2
        while len(self.active_futures) < target_active and self.final_process_queue:
            if self.active_futures and (
                self._inflight_est_bytes >= self._MAX_INFLIGHT_ESTIMATED_BYTES
                or self._inflight_raw_bytes >= self._MAX_INFLIGHT_RAW_BYTES
            ):
                break

            uid = self.final_process_queue.popleft()
            try:
                img_data = self.bk.readfile(uid)
                if img_data is None:
                    raise ValueError(tr("err_empty_bytes"))
                raw_len = len(img_data)
                est_mem = self._estimate_image_memory_bytes(img_data)
                source_ext = extract_extension(self._get_href(uid))
                future = self.executor.submit(
                    self._worker_task, uid, img_data, source_ext
                )
                self.active_futures[future] = uid
                self.active_future_mem[future] = (raw_len, est_mem)
                self._inflight_raw_bytes += raw_len
                self._inflight_est_bytes += est_mem
            except Exception as exc:
                err_msg = tr("err_read_img", uid=uid, exc=exc)
                print(err_msg)
                self.error_details.append(err_msg)
                self.skipped_image_ids.add(uid)
                self._increment_progress()

    def _increment_progress(self) -> None:
        self.completed_tasks += 1
        self.progress["value"] = self.completed_tasks

    def _refresh_progress_ui(self, force: bool = False) -> None:
        now = time.monotonic()
        if force or (now - self.last_update_time >= self._UI_THROTTLE_SEC):
            self.lbl_status.config(
                text=tr("status_processing", done=self.completed_tasks, total=self.total_tasks)
            )
            self.root.update_idletasks()
            self.last_update_time = now

    def _check_queue_and_refill(self) -> None:
        self._after_job = None
        if self._cancel_requested:
            return

        max_stage_per_tick = max(4, self.wm.threads * 2)
        processed_in_tick = 0

        while processed_in_tick < max_stage_per_tick:
            try:
                uid, status, payload = self.result_queue.get_nowait()
            except queue.Empty:
                break

            if status == "ok":
                (out_bytes, actual_pil_fmt, target_ext, target_mime), warnings_out = payload
                try:
                    self.committer.stage_processed_image(
                        uid, out_bytes, actual_pil_fmt, target_ext, target_mime
                    )
                    if warnings_out:
                        self.color_profile_warnings[uid] = "；".join(warnings_out)
                except Exception as exc:
                    err_msg = tr("err_stage_img", uid=uid, exc=exc)
                    print(err_msg)
                    self.error_details.append(err_msg)
                    self.skipped_image_ids.add(uid)
            elif status == "skipped_animated":
                reason_text = str(payload)
                print(tr("log_skip_animated", name=self._get_href(uid) or uid, reason=reason_text))
                self.animated_skipped_reasons[uid] = reason_text
                self.skipped_image_ids.add(uid)
            else:
                err_msg = tr("err_render_img", uid=uid, exc=payload)
                print(err_msg)
                self.error_details.append(err_msg)
                self.skipped_image_ids.add(uid)

            self._increment_progress()
            processed_in_tick += 1

        done_futures = [f for f in self.active_futures if f.done()]
        for future in done_futures:
            del self.active_futures[future]
            mem_info = self.active_future_mem.pop(future, None)
            if mem_info is not None:
                self._inflight_raw_bytes = max(0, self._inflight_raw_bytes - mem_info[0])
                self._inflight_est_bytes = max(0, self._inflight_est_bytes - mem_info[1])

        self._fill_executor()
        self._refresh_progress_ui()

        if (
            not self.active_futures
            and not self.final_process_queue
            and self.result_queue.empty()
        ):
            if self.executor is not None:
                self.executor.shutdown(wait=False)
                self.executor = None

            self._finalize_and_commit()
        else:
            self._after_job = self.root.after(
                self._POLL_INTERVAL_MS, self._check_queue_and_refill
            )

    def _finalize_and_commit(self) -> None:
        """全部渲染完成后执行事务提交：若前期有错误则中止提交以防半提交。"""
        if self.error_details:
            self.committer.cleanup()
            self._is_running = False
            self.lbl_status.config(text=tr("status_aborted"))
            messagebox.showerror(
                tr("title_aborted"),
                tr("msg_aborted", count=len(self.error_details), details="\n".join(self.error_details[:5])),
                parent=self.root,
            )
            self._set_ui_state(tk.NORMAL)
            return

        self.lbl_status.config(text=tr("status_committing"))
        self.root.update_idletasks()

        try:
            self.success_ids = self.committer.commit_all()
            # 同步更新 id_to_href_map 供控制台报告展示
            for sid in self.success_ids:
                try:
                    self.id_to_href_map[sid] = canonical_epub_path(
                        self.bk.id_to_href(sid) or sid
                    )
                except Exception:
                    pass
        except Exception as commit_exc:
            self.fatal_error = True
            self.discard_changes = True
            err_msg = tr("msg_commit_failed", exc=commit_exc)
            print(f"{err_msg}\n{traceback.format_exc()}")
            self.committer.cleanup()
            self._is_running = False
            self.lbl_status.config(text=tr("status_commit_failed"))
            messagebox.showerror(tr("title_commit_failed"), err_msg, parent=self.root)
            self.root.destroy()
            return

        self.committer.cleanup()
        self._is_running = False
        self._refresh_progress_ui(force=True)
        self.lbl_status.config(text=tr("status_done"))
        self._print_report(self.success_ids, self.skipped_image_ids)

        extra_lines: List[str] = []
        if self.committer.staged_href_map:
            extra_lines.append(
                tr(
                    "summary_converted",
                    count=len(self.committer.staged_href_map),
                    xhtml=self.committer.updated_xhtml_count,
                    css=self.committer.updated_css_count,
                )
            )
        if self.animated_skipped_reasons:
            extra_lines.append(
                tr("summary_animated", count=len(self.animated_skipped_reasons))
            )
        if self.color_profile_warnings:
            extra_lines.append(
                tr("summary_color_warn", count=len(self.color_profile_warnings))
            )
        extra_sync_msg = ("\n" + "\n".join(extra_lines)) if extra_lines else ""

        messagebox.showinfo(
            tr("title_done"),
            tr(
                "msg_done",
                success=len(self.success_ids),
                skipped=len(self.skipped_image_ids),
                extra=extra_sync_msg,
            ),
            parent=self.root,
        )
        self.root.destroy()

    def process_images_batch(
        self, final_process_queue: List[str], skipped_image_ids: Set[str]
    ) -> None:
        if not final_process_queue:
            self._is_running = False
            messagebox.showinfo(
                tr("title_finished"),
                tr("msg_no_matching_images"),
                parent=self.root,
            )
            self.root.destroy()
            return

        # 若本批次 PNG 将走降级无损压缩路径，弹出统一风格的温和提醒与安装指引（每会话仅提示一次）
        if (
            not self._imagequant_notice_shown
            and self.wm.needs_imagequant_fallback(final_process_queue, self._get_href)
        ):
            self._imagequant_notice_shown = True
            reason = self.wm.imagequant_unavailable_reason or tr("reason_iq_missing_short")
            _show_dependency_guide(
                reason,
                packages=["imagequant"],
                title=tr("dep_iq_title"),
                headline=tr("dep_iq_headline"),
                blocking=False,
                parent=self.root,
            )

        self._is_running = True
        self._set_ui_state(tk.DISABLED)
        self.lbl_status.config(text=tr("status_preflight"))
        self.root.update_idletasks()

        try:
            need_preflight = self.wm.output_format != "keep"
            self.committer.prepare_batch(need_cross_format_preflight=need_preflight)
        except Exception as pre_exc:
            self._is_running = False
            self.lbl_status.config(text=tr("status_preflight_failed"))
            messagebox.showerror(
                tr("title_preflight_failed"),
                tr("msg_preflight_failed", exc=pre_exc),
                parent=self.root,
            )
            self._set_ui_state(tk.NORMAL)
            return

        self.total_tasks = len(final_process_queue)
        self.completed_tasks = 0
        self.progress["maximum"] = self.total_tasks
        self.progress["value"] = 0
        self.lbl_status.config(text=tr("status_processing", done=0, total=self.total_tasks))

        self.success_ids = []
        self.skipped_image_ids = set(skipped_image_ids)
        self.animated_skipped_reasons = {}
        self.color_profile_warnings = {}
        self.error_details = []
        self.final_process_queue = deque(final_process_queue)
        self.last_update_time = time.monotonic()

        self.result_queue = queue.Queue()
        self.active_futures = {}
        self.active_future_mem = {}
        self._inflight_raw_bytes = 0
        self._inflight_est_bytes = 0
        self.executor = ThreadPoolExecutor(max_workers=self.wm.threads)

        self._fill_executor()
        self._after_job = self.root.after(
            self._POLL_INTERVAL_MS, self._check_queue_and_refill
        )

    def _print_report(
        self, success_ids: Iterable[str], skipped_image_ids: Iterable[str]
    ) -> None:
        success_list = list(success_ids)
        skipped_list = list(skipped_image_ids)

        print("=" * 50)
        print(tr("report_header"))
        print("=" * 50)
        print(tr("report_success", count=len(success_list)))
        if success_list:
            for sid in success_list:
                print(f"  - {self._get_href(sid) or sid}")
        else:
            print(tr("report_none"))

        if self.committer.staged_href_map:
            print(tr("report_converted", count=len(self.committer.staged_href_map)))
            for old_h, new_h in self.committer.staged_href_map.items():
                print(f"  - {old_h} -> {new_h}")
            print(
                tr(
                    "report_synced_refs",
                    xhtml=self.committer.updated_xhtml_count,
                    css=self.committer.updated_css_count,
                )
                + (tr("report_cover_updated") if self.committer.updated_cover_meta else "")
            )

        if self.animated_skipped_reasons:
            print(tr("report_animated", count=len(self.animated_skipped_reasons)))
            for aid, reason in self.animated_skipped_reasons.items():
                print(f"  - {self._get_href(aid) or aid} ({reason})")

        if self.color_profile_warnings:
            print(tr("report_color_warn", count=len(self.color_profile_warnings)))
            for cid, warn in self.color_profile_warnings.items():
                print(f"  - {self._get_href(cid) or cid} ({warn})")

        print(tr("report_skipped", count=len(skipped_list)))
        if skipped_list:
            for xid in skipped_list:
                anim_note = self.animated_skipped_reasons.get(xid)
                suffix = tr("report_anim_suffix", note=anim_note) if anim_note else ""
                print(f"  - {self._get_href(xid) or xid}{suffix}")
        else:
            print(tr("report_none"))
        print("=" * 50)

    def _scan_single_chapter(
        self,
        html_id: str,
        target_image_ids: Set[str],
        skipped_image_ids: Set[str],
    ) -> None:
        raw_html = self.bk.readfile(html_id)
        if raw_html is None:
            raise ValueError(tr("err_chapter_empty", name=self._get_href(html_id) or html_id))
        html_data, _ = safe_decode_text(raw_html, strict=False)
        href = self._get_href(html_id)

        parser = NativeEpubHTMLParser(
            self.wm, self.img_href_map, self.all_image_map, current_html_href=href
        )
        parser.feed(html_data)
        parser.close()

        html_stem = Path(normalize_href_basename(href)).stem
        if html_stem in self.wm.exclude_html_stems:
            skipped_image_ids.update(parser.extracted_ids)
            skipped_image_ids.update(parser.skipped_ids)
        else:
            target_image_ids.update(parser.extracted_ids)
            skipped_image_ids.update(parser.skipped_ids)

    def _scan_selected_chapters(
        self, selected_html_ids: List[str]
    ) -> Tuple[List[str], Set[str]]:
        """同步扫描接口（供无界面单测或直接调用复用）。"""
        target_image_ids: Set[str] = set()
        skipped_image_ids: Set[str] = set()
        for html_id in selected_html_ids:
            self._scan_single_chapter(html_id, target_image_ids, skipped_image_ids)
        return self._finalize_scan_sets(target_image_ids, skipped_image_ids)

    def _finalize_scan_sets(
        self, target_image_ids: Set[str], skipped_image_ids: Set[str]
    ) -> Tuple[List[str], Set[str]]:
        target_image_ids.difference_update(skipped_image_ids)
        final_process_queue: List[str] = []
        for img_id in target_image_ids:
            ext = extract_extension(self._get_href(img_id))
            if ext in self.wm.target_formats:
                final_process_queue.append(img_id)
            else:
                skipped_image_ids.add(img_id)
        return final_process_queue, skipped_image_ids

    def _recover_from_scan_error(self, exc: Exception) -> None:
        self._scan_after_job = None
        self._scan_state = None
        self._is_running = False
        self.lbl_status.config(text=tr("status_scan_failed"))
        self._set_ui_state(tk.NORMAL)
        messagebox.showerror(
            tr("title_scan_failed"),
            tr("msg_scan_failed", exc=exc),
            parent=self.root,
        )

    def _start_async_chapter_scan(self, selected_html_ids: List[str]) -> None:
        self._scan_state = {
            "pending": deque(selected_html_ids),
            "total": len(selected_html_ids),
            "scanned": 0,
            "target_image_ids": set(),
            "skipped_image_ids": set(),
        }
        self.progress["maximum"] = max(1, len(selected_html_ids))
        self.progress["value"] = 0
        self.lbl_status.config(text=tr("status_scanning", done=0, total=len(selected_html_ids)))
        self._scan_after_job = self.root.after(1, self._scan_chapters_chunk)

    def _scan_chapters_chunk(self) -> None:
        self._scan_after_job = None
        if self._cancel_requested or self._scan_state is None:
            self._scan_state = None
            return

        state = self._scan_state
        pending: Deque[str] = state["pending"]
        target_ids: Set[str] = state["target_image_ids"]
        skipped_ids: Set[str] = state["skipped_image_ids"]

        try:
            count = 0
            while pending and count < self._SCAN_CHUNK_SIZE:
                if self._cancel_requested:
                    self._scan_state = None
                    return
                html_id = pending.popleft()
                self._scan_single_chapter(html_id, target_ids, skipped_ids)
                state["scanned"] += 1
                count += 1

            self.progress["value"] = state["scanned"]
            self.lbl_status.config(
                text=tr("status_scanning", done=state["scanned"], total=state["total"])
            )
            self.root.update_idletasks()

            if pending:
                self._scan_after_job = self.root.after(1, self._scan_chapters_chunk)
                return

            final_process_queue, skipped_image_ids = self._finalize_scan_sets(
                target_ids, skipped_ids
            )
            self._scan_state = None
            self._on_chapter_scan_complete(final_process_queue, skipped_image_ids)
        except Exception as exc:
            print(f"{tr('log_scan_failed', exc=exc)}\n{traceback.format_exc()}")
            self._recover_from_scan_error(exc)

    def _on_chapter_scan_complete(
        self, final_process_queue: List[str], skipped_image_ids: Set[str]
    ) -> None:
        self.phase1_skipped_ids = skipped_image_ids

        if self.secondary_confirm_var.get():
            self.phase = 2
            self._is_running = False
            self.root.title(f"Watermarker-Air {APP_VERSION}{tr('title_phase2_suffix')}")
            self.lbl_title.config(text=tr("lbl_phase2_title"))
            self.lbl_hint.config(
                text=tr("lbl_phase2_hint"),
                foreground="#666666",
            )

            self.tree.delete(*self.tree.get_children())

            queue_set = set(final_process_queue)
            for index, (img_id, href) in enumerate(self.image_list):
                item_id = self.tree.insert(
                    parent="",
                    index=tk.END,
                    iid=f"img_{index}",
                    values=(img_id, href),
                )
                if img_id in queue_set:
                    self.tree.selection_add(item_id)

            self.lbl_status.config(
                text=tr("status_phase2", total=len(self.image_list), selected=len(queue_set))
            )
            self._set_ui_state(tk.NORMAL)
        else:
            self.process_images_batch(final_process_queue, skipped_image_ids)

    def run_action(self) -> None:
        if self._is_running or not self._can_start_processing():
            return

        if self.phase == 1:
            selected_items = [
                self.tree.item(i)["values"] for i in self.tree.selection()
            ]
            if not selected_items:
                messagebox.showwarning(
                    tr("title_notice"), tr("msg_select_chapter_first"), parent=self.root
                )
                return

            self._is_running = True
            self._set_ui_state(tk.DISABLED)
            selected_html_ids = [str(item[0]) for item in selected_items]
            self._start_async_chapter_scan(selected_html_ids)

        elif self.phase == 2:
            selected_set = set(self.tree.selection())
            if not selected_set:
                messagebox.showwarning(
                    tr("title_notice"),
                    tr("msg_select_image_first"),
                    parent=self.root,
                )
                return

            final_process_queue: List[str] = []
            skipped_image_ids: Set[str] = set(self.phase1_skipped_ids)

            for iid in self.tree.get_children():
                values = self.tree.item(iid)["values"]
                img_id = str(values[0])
                href = str(values[1]) if len(values) > 1 and values[1] else ""

                if iid not in selected_set:
                    skipped_image_ids.add(img_id)
                    continue

                if href:
                    ext = extract_extension(href)
                    if ext in self.wm.target_formats:
                        final_process_queue.append(img_id)
                        skipped_image_ids.discard(img_id)
                    else:
                        skipped_image_ids.add(img_id)
                else:
                    final_process_queue.append(img_id)
                    skipped_image_ids.discard(img_id)

            self.process_images_batch(final_process_queue, skipped_image_ids)


# ==========================================
# 9. 依赖引导弹窗与 Sigil 插件入口
# ==========================================
def _show_dependency_guide(
    err_msg: str,
    packages: Optional[List[str]] = None,
    title: Optional[str] = None,
    headline: Optional[str] = None,
    blocking: bool = True,
    parent: Optional[tk.Misc] = None,
) -> None:
    """显示统一风格的依赖缺失/降级安装引导弹窗（支持必选阻断与可选降级提醒）。"""
    pkg_list = packages if packages else ["Pillow"]
    if title is None:
        title = tr("dep_title_default")
    if headline is None:
        headline = tr("dep_headline_default")
    own_root: Optional[tk.Tk] = None
    if parent is None:
        own_root = tk.Tk()
        own_root.withdraw()
        master: tk.Misc = own_root
    else:
        master = parent

    guide_win = tk.Toplevel(master)
    guide_win.title(title)
    guide_win.geometry("620x370")
    if parent is not None:
        guide_win.transient(parent)
        guide_win.grab_set()

    os_font, code_font = get_platform_fonts()
    ui_font = (os_font, 10)
    mono_font = (code_font, 10)

    guide_win.update_idletasks()
    win_x = max(0, (guide_win.winfo_screenwidth() - 620) // 2)
    win_y = max(0, (guide_win.winfo_screenheight() - 370) // 2)
    guide_win.geometry(f"+{win_x}+{win_y}")

    top_frame = tk.Frame(guide_win, padx=25, pady=20)
    top_frame.pack(fill=tk.BOTH, expand=True)

    headline_color = "#d9534f" if blocking else "#d97706"
    tk.Label(
        top_frame,
        text=headline,
        font=(os_font, 12, "bold"),
        fg=headline_color,
        wraplength=560,
        justify=tk.LEFT,
    ).pack(anchor=tk.W, pady=(0, 10))

    reason_prefix = tr("dep_reason_blocking") if blocking else tr("dep_reason_fallback")
    extra_hint = tr("dep_hint_blocking") if blocking else tr("dep_hint_fallback")
    info_text = tr(
        "dep_info_body",
        reason_prefix=reason_prefix,
        err_msg=err_msg,
        extra_hint=extra_hint,
    )
    tk.Label(
        top_frame, text=info_text, justify=tk.LEFT, font=ui_font, wraplength=560
    ).pack(anchor=tk.W)

    pkg_args = " ".join(pkg_list)
    cmd_str = f'"{sys.executable}" -m pip install {pkg_args} --target="{_VENDOR_DIR}"'

    text_box = tk.Text(
        top_frame, height=3, width=72, bg="#f5f6f7", font=mono_font, relief=tk.FLAT
    )
    text_box.insert(tk.END, cmd_str)
    text_box.config(state=tk.DISABLED)
    text_box.pack(pady=14, fill=tk.X)

    def copy_cmd() -> None:
        guide_win.clipboard_clear()
        guide_win.clipboard_append(cmd_str)
        messagebox.showinfo(
            tr("title_copied"),
            tr("msg_copied"),
            parent=guide_win,
        )

    btn_row = ttk.Frame(top_frame)
    btn_row.pack(fill=tk.X, pady=(4, 0))
    ttk.Button(
        btn_row, text=tr("btn_copy_cmd"), command=copy_cmd, padding=5
    ).pack(side=tk.LEFT)
    close_text = tr("btn_continue_fallback") if not blocking else tr("btn_close")
    ttk.Button(
        btn_row, text=close_text, command=guide_win.destroy, padding=5
    ).pack(side=tk.RIGHT)

    guide_win.wait_window()
    if own_root is not None:
        own_root.destroy()


def run(bk: Any) -> int:
    """Sigil 插件主入口：返回 0 提交变更，返回非 0 由 Sigil 自动丢弃全部变更。"""
    set_ui_language(detect_ui_language(bk))

    if sys.platform == "win32":
        try:
            import ctypes

            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass

    err_msg = check_dependencies()
    if err_msg:
        _show_dependency_guide(err_msg, packages=["Pillow"], blocking=True)
        return -1

    config_path = resolve_sigil_prefs_json_path(bk)
    wm: Optional[SigilWatermarker] = None
    startup_wm_error: Optional[str] = None
    resvg_startup_error: Optional[str] = None
    try:
        wm = SigilWatermarker(config_path, bk=bk)
    except ResvgDependencyError as exc:
        print(tr("log_resvg_missing", exc=exc))
        resvg_startup_error = str(exc)
        startup_wm_error = str(exc)
    except Exception as exc:
        print(tr("log_config_guide", exc=exc))
        startup_wm_error = str(exc)

    text_items = list(bk.text_iter())

    try:
        root = tk.Tk()
        app = WatermarkApp(
            root,
            bk,
            wm,
            config_path,
            text_items,
            startup_wm_error=startup_wm_error,
        )
        if resvg_startup_error is not None:
            root.after(
                100,
                lambda msg=resvg_startup_error: _show_dependency_guide(
                    msg,
                    packages=["resvg-py"],
                    title=tr("dep_resvg_title"),
                    headline=tr("dep_resvg_headline_config"),
                    blocking=True,
                    parent=root,
                ),
            )
        root.mainloop()
        return -1 if (app.fatal_error or app.discard_changes) else 0
    except Exception:
        print(traceback.format_exc())
        return -1


if __name__ == "__main__":
    print(tr("msg_run_in_sigil"))