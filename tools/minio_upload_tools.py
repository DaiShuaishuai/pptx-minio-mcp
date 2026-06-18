"""
One-shot PPTX generation and MinIO upload tool.

The presentation itself is generated through the upstream Office PowerPoint MCP
utilities. This file only orchestrates generation, local isolation, upload, and
download URL creation.
"""
from datetime import datetime, timezone
import ast
import json
import os
import re
import shutil
import tempfile
import uuid
from typing import Any, Dict, List, Optional

from mcp.server.fastmcp import FastMCP
from mcp.types import ToolAnnotations
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

import utils as ppt_utils
import utils.template_utils as template_utils
from utils.minio_utils import (
    build_object_key,
    ensure_pptx_filename,
    load_minio_config,
    sanitize_path_part,
    upload_pptx_and_presign,
    load_env_files,
    parse_bool,
)

PREMIUM_THEMES = {
    "modern_blue": {
        "bg": (245, 248, 252),
        "ink": (17, 24, 39),
        "muted": (91, 105, 135),
        "primary": (20, 61, 143),
        "primary_dark": (8, 24, 64),
        "accent": (29, 185, 243),
        "accent2": (255, 184, 77),
        "card": (255, 255, 255),
        "soft": (231, 242, 255),
    },
    "premium_ai": {
        "bg": (245, 248, 252),
        "ink": (17, 24, 39),
        "muted": (91, 105, 135),
        "primary": (20, 61, 143),
        "primary_dark": (8, 24, 64),
        "accent": (29, 185, 243),
        "accent2": (255, 184, 77),
        "card": (255, 255, 255),
        "soft": (231, 242, 255),
    },
    "elegant_green": {
        "bg": (246, 249, 245),
        "ink": (29, 48, 43),
        "muted": (88, 111, 104),
        "primary": (36, 115, 92),
        "primary_dark": (16, 61, 49),
        "accent": (91, 192, 150),
        "accent2": (221, 169, 75),
        "card": (255, 255, 255),
        "soft": (228, 244, 237),
    },
    "minimalist_mono": {
        "bg": (247, 247, 245),
        "ink": (24, 24, 27),
        "muted": (100, 100, 105),
        "primary": (46, 46, 50),
        "primary_dark": (12, 12, 14),
        "accent": (108, 120, 255),
        "accent2": (255, 176, 68),
        "card": (255, 255, 255),
        "soft": (236, 236, 234),
    },
    "warm_story": {
        "bg": (252, 247, 239),
        "ink": (54, 42, 34),
        "muted": (124, 102, 84),
        "primary": (169, 91, 47),
        "primary_dark": (83, 48, 34),
        "accent": (231, 132, 73),
        "accent2": (244, 190, 99),
        "card": (255, 252, 247),
        "soft": (248, 230, 211),
    },
    "executive_dark": {
        "bg": (244, 247, 251),
        "ink": (14, 23, 42),
        "muted": (89, 102, 128),
        "primary": (30, 41, 59),
        "primary_dark": (2, 6, 23),
        "accent": (56, 189, 248),
        "accent2": (250, 204, 21),
        "card": (255, 255, 255),
        "soft": (226, 232, 240),
    },
    "academic_clean": {
        "bg": (248, 250, 252),
        "ink": (31, 41, 55),
        "muted": (94, 106, 124),
        "primary": (37, 99, 135),
        "primary_dark": (15, 52, 77),
        "accent": (14, 165, 167),
        "accent2": (217, 119, 6),
        "card": (255, 255, 255),
        "soft": (226, 245, 246),
    },
    "creative_gradient": {
        "bg": (251, 246, 255),
        "ink": (35, 24, 55),
        "muted": (100, 83, 122),
        "primary": (91, 70, 179),
        "primary_dark": (40, 32, 94),
        "accent": (255, 104, 120),
        "accent2": (255, 197, 92),
        "card": (255, 255, 255),
        "soft": (240, 226, 255),
    },
}

STYLE_THEME_MAP = {
    "premium_ai": "premium_ai",
    "modern_business": "premium_ai",
    "premium": "premium_ai",
    "timeline_blue": "premium_ai",
    "executive_dark": "executive_dark",
    "warm_story": "warm_story",
    "minimalist": "minimalist_mono",
    "minimalist_mono": "minimalist_mono",
    "academic_clean": "academic_clean",
    "emerald_business": "elegant_green",
    "creative_gradient": "creative_gradient",
}

DESIGN_SYSTEM_THEMES = {
    "dark_tech": {
        "bg": (6, 10, 25),
        "bg2": (11, 20, 48),
        "surface": (16, 30, 68),
        "surface2": (22, 43, 92),
        "ink": (242, 247, 255),
        "muted": (166, 185, 216),
        "primary": (72, 141, 255),
        "accent": (34, 211, 238),
        "accent2": (251, 191, 36),
        "line": (63, 92, 150),
        "dark": True,
    },
    "modern_business": {
        "bg": (245, 248, 252),
        "bg2": (231, 239, 251),
        "surface": (255, 255, 255),
        "surface2": (237, 244, 255),
        "ink": (18, 28, 45),
        "muted": (86, 104, 134),
        "primary": (21, 74, 162),
        "accent": (14, 165, 233),
        "accent2": (245, 158, 11),
        "line": (202, 214, 235),
        "dark": False,
    },
    "academic_clean": {
        "bg": (248, 250, 252),
        "bg2": (236, 246, 248),
        "surface": (255, 255, 255),
        "surface2": (229, 245, 247),
        "ink": (30, 41, 59),
        "muted": (88, 104, 124),
        "primary": (15, 82, 114),
        "accent": (13, 148, 136),
        "accent2": (217, 119, 6),
        "line": (203, 213, 225),
        "dark": False,
    },
    "warm_story": {
        "bg": (252, 247, 239),
        "bg2": (249, 233, 215),
        "surface": (255, 252, 247),
        "surface2": (248, 229, 208),
        "ink": (58, 43, 34),
        "muted": (123, 99, 82),
        "primary": (154, 83, 45),
        "accent": (225, 113, 54),
        "accent2": (242, 184, 77),
        "line": (231, 205, 181),
        "dark": False,
    },
    "minimalist": {
        "bg": (247, 247, 244),
        "bg2": (235, 235, 230),
        "surface": (255, 255, 255),
        "surface2": (239, 239, 235),
        "ink": (24, 24, 27),
        "muted": (96, 96, 102),
        "primary": (38, 38, 42),
        "accent": (92, 104, 255),
        "accent2": (255, 176, 68),
        "line": (214, 214, 209),
        "dark": False,
    },
}

DESIGN_THEME_ALIASES = {
    "premium_ai": "dark_tech",
    "executive_dark": "dark_tech",
    "timeline_blue": "dark_tech",
    "creative_gradient": "dark_tech",
    "minimalist_mono": "minimalist",
    "elegant_green": "academic_clean",
}

CONTENT_TEMPLATE_ROTATION = [
    "text_with_image",
    "three_column_layout",
    "two_column_text",
    "split_screen_comparison",
    "process_flow",
]

AVAILABLE_PLANNER_TEMPLATES = {
    "title_slide",
    "minimalist_hero",
    "neon_cyberpunk",
    "agenda_slide",
    "chapter_intro",
    "thank_you_slide",
    "text_with_image",
    "three_column_layout",
    "two_column_text",
    "key_metrics_dashboard",
    "timeline_slide",
    "process_flow",
    "before_after_comparison",
    "split_screen_comparison",
    "quote_testimonial",
    "data_table_slide",
    "team_introduction",
    "product_showcase",
}


def _theme(color_scheme: str) -> Dict[str, tuple]:
    return PREMIUM_THEMES.get(color_scheme, PREMIUM_THEMES.get("premium_ai"))


def _select_auto_style(title: str, topic: str, slides: Optional[List[Dict[str, Any]]]) -> str:
    text_parts = [title or "", topic or ""]
    for slide in slides or []:
        text_parts.append(str(slide.get("title") or ""))
        text_parts.append(str(slide.get("content") or ""))
        text_parts.extend([str(item) for item in _slide_items(slide)])
    text = " ".join(text_parts).lower()

    if any(word in text for word in ["历程", "发展史", "时间线", "阶段", "年代", "1950", "1960", "1970", "1980", "1990", "2000", "2010", "2020"]):
        return "timeline_blue"
    if any(word in text for word in ["战略", "商业", "企业", "管理", "增长", "市场", "融资", "董事会"]):
        return "executive_dark"
    if any(word in text for word in ["教育", "研究", "学术", "课程", "报告", "论文"]):
        return "academic_clean"
    if any(word in text for word in ["品牌", "营销", "创意", "设计", "活动", "故事"]):
        return "warm_story"
    return "premium_ai"


def _normalize_visual_style(visual_style: str, title: str, topic: str, slides: Optional[List[Dict[str, Any]]]) -> str:
    style = str(visual_style or "auto").strip().lower()
    if style == "auto":
        return _select_auto_style(title, topic, slides)
    return style


def _theme_for_style(color_scheme: str, visual_style: str) -> Dict[str, tuple]:
    if color_scheme and color_scheme != "modern_blue":
        return _theme(color_scheme)
    return _theme(STYLE_THEME_MAP.get(visual_style, "premium_ai"))


def _rgb(color: tuple) -> RGBColor:
    return RGBColor(color[0], color[1], color[2])


def _set_shape_fill(shape, color: tuple, transparency: int = 0):
    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb(color)
    try:
        shape.fill.transparency = transparency / 100 if transparency > 1 else transparency
    except Exception:
        pass
    shape.line.fill.background()


def _set_line(shape, color: tuple, width: float = 1.0):
    shape.line.color.rgb = _rgb(color)
    shape.line.width = Pt(width)


def _add_text(slide, text: str, left: float, top: float, width: float, height: float,
              font_size: int, color: tuple, bold: bool = False,
              align=PP_ALIGN.LEFT, font_name: str = "Microsoft YaHei UI"):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.vertical_anchor = MSO_ANCHOR.TOP
    p = frame.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = _rgb(color)
    return box


def _add_background(slide, theme: Dict[str, tuple], dark: bool = False):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    _set_shape_fill(bg, theme["primary_dark"] if dark else theme["bg"])

    if dark:
        orb = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9.3), Inches(-1.1), Inches(4.8), Inches(4.8))
        _set_shape_fill(orb, theme["accent"], 35)
        orb2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(-1.2), Inches(5.2), Inches(3.5), Inches(3.5))
        _set_shape_fill(orb2, theme["primary"], 20)
    else:
        band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(0.16))
        _set_shape_fill(band, theme["accent"])
        orb = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.7), Inches(-0.9), Inches(3.4), Inches(3.4))
        _set_shape_fill(orb, theme["soft"], 10)


def _add_pill(slide, text: str, left: float, top: float, width: float, theme: Dict[str, tuple], dark: bool = False):
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(0.42))
    _set_shape_fill(pill, theme["accent"] if dark else theme["soft"], 0)
    _add_text(slide, text, left + 0.18, top + 0.08, width - 0.36, 0.25, 10, theme["primary_dark"] if not dark else (255, 255, 255), True, PP_ALIGN.CENTER)


def _add_card(slide, left: float, top: float, width: float, height: float, theme: Dict[str, tuple],
              title: str, body: str = "", number: Optional[str] = None):
    shadow = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left + 0.04), Inches(top + 0.06), Inches(width), Inches(height))
    _set_shape_fill(shadow, (200, 210, 225), 55)
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    _set_shape_fill(card, theme["card"])
    _set_line(card, (226, 232, 240), 0.8)

    if number:
        badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(left + 0.22), Inches(top + 0.24), Inches(0.54), Inches(0.54))
        _set_shape_fill(badge, theme["primary"])
        _add_text(slide, number, left + 0.22, top + 0.35, 0.54, 0.22, 9, (255, 255, 255), True, PP_ALIGN.CENTER)
        text_left = left + 0.92
        text_width = width - 1.15
    else:
        text_left = left + 0.28
        text_width = width - 0.56

    _add_text(slide, title, text_left, top + 0.25, text_width, 0.46, 16, theme["ink"], True)
    if body:
        _add_text(slide, body, text_left, top + 0.86, text_width, max(0.45, height - 1.0), 12, theme["muted"])


def _slide_items(slide: Dict[str, Any]) -> List[str]:
    items = slide.get("bullets") or slide.get("items") or []
    if isinstance(items, str):
        items = [line.strip("-• 　") for line in items.splitlines() if line.strip()]
    return [str(item).strip() for item in items if str(item).strip()]


def _content_text(slide: Dict[str, Any]) -> str:
    items = _slide_items(slide)
    if items:
        return "\n".join(items[:5])
    return str(slide.get("content") or slide.get("subtitle") or "").strip()


def _slide_title(slide: Dict[str, Any], fallback: str) -> str:
    return str(slide.get("title") or slide.get("name") or fallback).strip()


def _list_text(items: Optional[List[Any]], fallback: str = "", limit: int = 6) -> str:
    values = []
    for item in items or []:
        if isinstance(item, dict):
            text = str(item.get("text") or item.get("title") or item.get("label") or item.get("value") or "").strip()
        else:
            text = str(item).strip()
        if text:
            values.append(text)
    if not values and fallback:
        values = [line.strip(" -•\t") for line in str(fallback).splitlines() if line.strip()]
    return "\n".join([f"• {value}" for value in values[:limit]]) if values else fallback


def _numbered_text(items: Optional[List[Any]], fallback: str = "", limit: int = 8) -> str:
    values = []
    for item in items or []:
        if isinstance(item, dict):
            text = str(item.get("text") or item.get("title") or item.get("label") or item.get("value") or "").strip()
        else:
            text = str(item).strip()
        if text:
            values.append(text)
    if not values and fallback:
        values = [line.strip(" -•\t") for line in str(fallback).splitlines() if line.strip()]
    return "\n\n".join([f"{index + 1}. {value}" for index, value in enumerate(values[:limit])]) if values else fallback


def _split_items(items: List[str], groups: int) -> List[List[str]]:
    buckets = [[] for _ in range(groups)]
    for index, item in enumerate(items):
        buckets[index % groups].append(item)
    return buckets


def _metric_values(slide: Dict[str, Any], fallback_items: List[str]) -> List[Dict[str, str]]:
    metrics = slide.get("metrics") or []
    normalized = []
    for metric in metrics[:3]:
        if isinstance(metric, dict):
            normalized.append({
                "label": str(metric.get("label") or metric.get("name") or "指标").strip(),
                "value": str(metric.get("value") or metric.get("number") or metric.get("text") or "N/A").strip(),
            })
        else:
            normalized.append({"label": "指标", "value": str(metric).strip()})
    for item in fallback_items:
        if len(normalized) >= 3:
            break
        match = re.search(r"([0-9]+(?:\.[0-9]+)?%?|[0-9]+x|[0-9]+倍|[0-9]+万|[0-9]+亿)", item, re.IGNORECASE)
        normalized.append({
            "label": item.replace(match.group(1), "").strip(" ：:-")[:18] if match else item[:18],
            "value": match.group(1) if match else str(len(normalized) + 1),
        })
    defaults = [
        {"label": "效率提升", "value": "40%"},
        {"label": "成本下降", "value": "25%"},
        {"label": "响应速度", "value": "3x"},
    ]
    while len(normalized) < 3:
        normalized.append(defaults[len(normalized)])
    return normalized[:3]


def _normalize_layout_engine(layout_engine: str, visual_style: str) -> str:
    engine = str(layout_engine or "design_system").strip().lower()
    if engine in {"design_system", "design-system", "controlled", "stable"}:
        return "design_system"
    if engine in {"upstream_templates", "upstream-templates", "template_planner", "template-planner", "templates"}:
        return "upstream_templates"
    if engine in {"premium", "premium-simple", "simple"}:
        return "premium_simple"
    if engine in {"classic", "classic_template", "upstream", "upstream_template"}:
        return "classic_template"
    if str(visual_style or "").strip().lower() in {"classic_template", "upstream_template"}:
        return "classic_template"
    return "design_system"


def _cover_template_for_profile(design_profile: str, visual_style: str) -> str:
    profile = str(design_profile or "auto").strip().lower()
    style = str(visual_style or "auto").strip().lower()
    if profile in {"minimal", "minimalist"} or style in {"minimalist", "minimalist_mono"}:
        return "minimalist_hero"
    if profile in {"creative", "cyber", "future"} or style in {"creative_gradient", "premium_ai", "timeline_blue"}:
        return "neon_cyberpunk"
    return "title_slide"


def _choose_planner_template(
    slide: Dict[str, Any],
    index: int,
    total: int,
    visual_style: str,
    design_profile: str,
    layout_diversity: str,
    previous_template: Optional[str],
) -> str:
    explicit = str(slide.get("template_id") or "").strip()
    if explicit in AVAILABLE_PLANNER_TEMPLATES:
        return explicit

    slide_type = str(slide.get("type") or slide.get("layout") or "bullets").strip().lower()
    items = _slide_items(slide)
    diversity = str(layout_diversity or "high").strip().lower()

    direct_map = {
        "agenda": "agenda_slide",
        "toc": "agenda_slide",
        "contents": "agenda_slide",
        "chapter": "chapter_intro",
        "section": "chapter_intro",
        "closing": "thank_you_slide",
        "thanks": "thank_you_slide",
        "thank_you": "thank_you_slide",
        "metrics": "key_metrics_dashboard",
        "metric": "key_metrics_dashboard",
        "kpi": "key_metrics_dashboard",
        "dashboard": "key_metrics_dashboard",
        "timeline": "timeline_slide",
        "history": "timeline_slide",
        "process": "process_flow",
        "flow": "process_flow",
        "steps": "process_flow",
        "before-after": "before_after_comparison",
        "before_after": "before_after_comparison",
        "comparison": "split_screen_comparison",
        "compare": "split_screen_comparison",
        "two-column": "two_column_text",
        "two_column": "two_column_text",
        "columns": "two_column_text",
        "quote": "quote_testimonial",
        "testimonial": "quote_testimonial",
        "table": "data_table_slide",
        "data": "data_table_slide",
        "team": "team_introduction",
        "people": "team_introduction",
        "product": "product_showcase",
        "showcase": "product_showcase",
        "solution": "product_showcase",
        "three-column": "three_column_layout",
        "three_column": "three_column_layout",
        "image": "text_with_image",
        "full-image": "text_with_image",
    }

    if index == 0 or slide_type in {"title", "cover"}:
        return _cover_template_for_profile(design_profile, visual_style)

    if slide_type in direct_map:
        return direct_map[slide_type]

    text = " ".join([_slide_title(slide, ""), str(slide.get("content") or ""), *items]).lower()
    if any(token in text for token in ["%", "kpi", "roi", "指标", "数据", "增长", "效率", "成本"]):
        return "key_metrics_dashboard"
    if any(token in text for token in ["流程", "路径", "步骤", "落地", "阶段"]) and len(items) <= 5:
        return "process_flow"
    if any(token in text for token in ["对比", "机会", "挑战", "before", "after", "优势", "劣势"]):
        return "split_screen_comparison"
    if any(token in text for token in ["时间线", "历程", "阶段", "年份", "202", "201", "200", "199"]):
        return "timeline_slide"

    if diversity == "low":
        return "text_with_image"

    pool = CONTENT_TEMPLATE_ROTATION
    choice = pool[index % len(pool)]
    if diversity == "high" and previous_template == choice:
        choice = pool[(index + 1) % len(pool)]
    return choice


def _planned_template_content(slide: Dict[str, Any], index: int, total: int, title: str, topic: str, template_id: str) -> Dict[str, Any]:
    slide_title = _slide_title(slide, title if index == 0 else f"{title} - {index + 1}")
    subtitle = str(slide.get("subtitle") or slide.get("content") or topic or "").strip()
    items = _slide_items(slide)
    content = _list_text(items, subtitle)

    if template_id == "title_slide":
        return {"title": slide_title, "subtitle": subtitle or topic, "author": str(slide.get("author") or "").strip()}
    if template_id == "minimalist_hero":
        return {"hero_title": slide_title}
    if template_id == "neon_cyberpunk":
        return {"cyber_title": slide_title, "cyber_content": content or subtitle}
    if template_id == "agenda_slide":
        return {"title": slide_title or "目录", "agenda_items": _numbered_text(items, subtitle, 10)}
    if template_id == "chapter_intro":
        return {
            "chapter_number": str(slide.get("chapter_number") or f"{index:02d}"),
            "chapter_title": slide_title,
            "chapter_description": subtitle or content or "本章节围绕关键问题、核心观点与行动建议展开。",
        }
    if template_id == "thank_you_slide":
        return {
            "thank_you": slide_title or "谢谢",
            "questions": str(slide.get("questions") or slide.get("content") or "欢迎交流与讨论"),
            "contact": str(slide.get("contact") or ""),
        }
    if template_id == "three_column_layout":
        chunks = _split_items(items or [subtitle], 3)
        return {
            "title": slide_title,
            "content_1": _list_text(chunks[0], "核心观点"),
            "content_2": _list_text(chunks[1], "关键支撑"),
            "content_3": _list_text(chunks[2], "行动建议"),
        }
    if template_id == "two_column_text":
        left = slide.get("left") or slide.get("left_bullets") or []
        right = slide.get("right") or slide.get("right_bullets") or []
        if not left and not right:
            chunks = _split_items(items or [subtitle], 2)
            left, right = chunks[0], chunks[1]
        return {
            "title": slide_title,
            "content_left": _list_text(left, str(slide.get("left_content") or "核心机会")),
            "content_right": _list_text(right, str(slide.get("right_content") or "关键挑战")),
        }
    if template_id == "key_metrics_dashboard":
        metrics = _metric_values(slide, items)
        return {
            "title": slide_title,
            "metric_1_value": metrics[0]["value"],
            "metric_1_label": metrics[0]["label"],
            "metric_2_value": metrics[1]["value"],
            "metric_2_label": metrics[1]["label"],
            "metric_3_value": metrics[2]["value"],
            "metric_3_label": metrics[2]["label"],
        }
    if template_id == "timeline_slide":
        milestones = items or [subtitle or "关键阶段"]
        while len(milestones) < 4:
            milestones.append(f"阶段 {len(milestones) + 1}")
        return {
            "title": slide_title,
            "milestone_1_text": milestones[0],
            "milestone_2_text": milestones[1],
            "milestone_3_text": milestones[2],
            "milestone_4_text": milestones[3],
        }
    if template_id == "process_flow":
        steps = items or [subtitle or "明确目标", "准备数据", "试点验证"]
        while len(steps) < 3:
            steps.append(f"步骤 {len(steps) + 1}")
        return {
            "title": slide_title,
            "step_1_number": "01",
            "step_1_text": steps[0],
            "step_2_number": "02",
            "step_2_text": steps[1],
            "step_3_number": "03",
            "step_3_text": steps[2],
            "process_benefits": _list_text(steps[3:], "形成可复制、可评估、可持续优化的落地闭环", 5),
        }
    if template_id == "before_after_comparison":
        left = slide.get("left") or slide.get("before") or slide.get("left_bullets") or []
        right = slide.get("right") or slide.get("after") or slide.get("right_bullets") or []
        if not left and not right:
            chunks = _split_items(items or [subtitle], 2)
            left, right = chunks[0], chunks[1]
        return {
            "title": slide_title,
            "vs_text": "VS",
            "left_header": str(slide.get("left_title") or slide.get("before_title") or "之前"),
            "content_left": _list_text(left, "流程割裂、效率较低、体验不稳定"),
            "right_header": str(slide.get("right_title") or slide.get("after_title") or "之后"),
            "content_right": _list_text(right, "流程自动化、效率提升、结果可追踪"),
            "improvement_text": str(slide.get("improvement") or "整体能力提升"),
        }
    if template_id == "split_screen_comparison":
        left = slide.get("left") or slide.get("left_bullets") or []
        right = slide.get("right") or slide.get("right_bullets") or []
        if not left and not right:
            chunks = _split_items(items or [subtitle], 2)
            left, right = chunks[0], chunks[1]
        return {
            "main_title": slide_title,
            "left_title": str(slide.get("left_title") or "传统方式"),
            "right_title": str(slide.get("right_title") or "智能方式"),
            "left_content": _list_text(left, "人工处理\n响应较慢\n难以规模化"),
            "right_content": _list_text(right, "自动化执行\n实时反馈\n持续优化"),
        }
    if template_id == "quote_testimonial":
        return {
            "quote_text": str(slide.get("quote") or slide.get("content") or slide_title),
            "attribution": str(slide.get("attribution") or slide.get("author") or ""),
        }
    if template_id == "data_table_slide":
        return {
            "title": slide_title,
            "insights": str(slide.get("insights") or slide.get("content") or "关键洞察：核心指标持续改善，建议进入下一阶段验证。"),
        }
    if template_id == "team_introduction":
        members = slide.get("members") or []
        defaults = [{"name": "业务负责人", "role": "目标与场景"}, {"name": "技术负责人", "role": "系统与集成"}, {"name": "运营负责人", "role": "推广与优化"}]
        while len(members) < 3:
            members.append(defaults[len(members)])
        return {
            "title": slide_title,
            "member_1_name": str(members[0].get("name") if isinstance(members[0], dict) else members[0]),
            "member_1_role": str(members[0].get("role") if isinstance(members[0], dict) else "核心成员"),
            "member_2_name": str(members[1].get("name") if isinstance(members[1], dict) else members[1]),
            "member_2_role": str(members[1].get("role") if isinstance(members[1], dict) else "核心成员"),
            "member_3_name": str(members[2].get("name") if isinstance(members[2], dict) else members[2]),
            "member_3_role": str(members[2].get("role") if isinstance(members[2], dict) else "核心成员"),
            "team_description": subtitle or "跨职能团队协同推进，确保方案从试点走向规模化落地。",
        }
    if template_id == "product_showcase":
        metrics = _metric_values(slide, items)
        return {
            "product_title": slide_title,
            "product_features": content or subtitle,
            "highlight_1_text": f"{metrics[0]['value']}\n{metrics[0]['label']}",
            "highlight_2_text": f"{metrics[1]['value']}\n{metrics[1]['label']}",
            "cta_button": str(slide.get("cta") or "进入下一步"),
        }
    return {"title": slide_title, "content": content or subtitle, "call_to_action": str(slide.get("cta") or "")}


def _normalize_design_theme_key(theme: str, visual_style: str) -> str:
    key = str(theme or "").strip().lower()
    if not key or key == "auto":
        key = str(visual_style or "dark_tech").strip().lower()
    key = DESIGN_THEME_ALIASES.get(key, key)
    return key if key in DESIGN_SYSTEM_THEMES else "dark_tech"


def _design_theme(theme: str, visual_style: str) -> Dict[str, Any]:
    return DESIGN_SYSTEM_THEMES[_normalize_design_theme_key(theme, visual_style)]


def _raw_items(slide: Dict[str, Any]) -> List[Any]:
    items = slide.get("items")
    if items is None:
        items = slide.get("bullets")
    if items is None:
        items = []
    if isinstance(items, str):
        return [line.strip(" -•\t") for line in items.splitlines() if line.strip()]
    if isinstance(items, list):
        return items
    return [items]


def _item_text(item: Any, fallback: str = "") -> str:
    if isinstance(item, dict):
        return str(item.get("text") or item.get("content") or item.get("title") or item.get("label") or fallback).strip()
    return str(item or fallback).strip()


def _item_label(item: Any, index: int) -> str:
    if isinstance(item, dict):
        label = str(item.get("label") or item.get("year") or item.get("value") or "").strip()
        if label:
            return label
    text = _item_text(item)
    match = re.search(r"(\d{4}s?|\d{4}|[一二三四五六七八九十]+、|第[一二三四五六七八九十0-9]+)", text)
    return match.group(1).strip("、") if match else f"{index + 1:02d}"


def _design_slide_type(slide: Dict[str, Any], index: int) -> str:
    slide_type = str(slide.get("type") or slide.get("layout") or "bullets").strip().lower()
    aliases = {
        "title": "cover",
        "cover": "cover",
        "toc": "agenda",
        "contents": "agenda",
        "section": "section",
        "chapter": "section",
        "three-column": "cards",
        "three_column": "cards",
        "two-column": "comparison",
        "two_column": "comparison",
        "columns": "comparison",
        "before-after": "comparison",
        "before_after": "comparison",
        "compare": "comparison",
        "kpi": "metrics",
        "dashboard": "metrics",
        "flow": "process",
        "steps": "process",
        "testimonial": "quote",
        "thanks": "closing",
        "thank_you": "closing",
    }
    if index == 0:
        return "cover"
    return aliases.get(slide_type, slide_type)


def _add_design_background(slide, theme: Dict[str, Any]):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    _set_shape_fill(bg, theme["bg"])
    side = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.16), Inches(7.5))
    _set_shape_fill(side, theme["accent"])
    orb = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10.2), Inches(-1.15), Inches(4.1), Inches(4.1))
    _set_shape_fill(orb, theme["surface2"], 20 if theme["dark"] else 5)
    orb2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(-1.0), Inches(5.65), Inches(2.6), Inches(2.6))
    _set_shape_fill(orb2, theme["bg2"], 10)
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.82), Inches(6.92), Inches(11.7), Inches(0.02))
    _set_shape_fill(line, theme["line"], 10)


def _add_design_kicker(slide, text: str, theme: Dict[str, Any], left: float = 0.82, top: float = 0.56, width: float = 2.2):
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(0.34))
    _set_shape_fill(pill, theme["surface2"], 5)
    _set_line(pill, theme["line"], 0.7)
    _add_text(slide, text, left + 0.15, top + 0.075, width - 0.3, 0.16, 8, theme["accent"], True, PP_ALIGN.CENTER)


def _add_design_title(slide, title: str, theme: Dict[str, Any], subtitle: str = "", kicker: str = "PRESENTATION"):
    _add_design_kicker(slide, kicker, theme)
    _add_text(slide, title, 0.82, 1.0, 10.8, 0.62, 30, theme["ink"], True)
    if subtitle:
        _add_text(slide, subtitle, 0.86, 1.62, 9.8, 0.34, 13, theme["muted"])
    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.86), Inches(2.04), Inches(1.45), Inches(0.06))
    _set_shape_fill(accent, theme["accent"])


def _add_design_card(slide, left: float, top: float, width: float, height: float, theme: Dict[str, Any],
                     title: str, body: str = "", number: Optional[str] = None, accent: Optional[tuple] = None):
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    _set_shape_fill(card, theme["surface"], 0)
    _set_line(card, theme["line"], 0.8)
    text_left = left + 0.28
    text_width = width - 0.56
    if number:
        badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(left + 0.26), Inches(top + 0.25), Inches(0.48), Inches(0.48))
        _set_shape_fill(badge, accent or theme["accent"])
        _add_text(slide, number, left + 0.26, top + 0.36, 0.48, 0.16, 7, theme["bg"] if theme["dark"] else (255, 255, 255), True, PP_ALIGN.CENTER)
        text_left = left + 0.88
        text_width = width - 1.08
    _add_text(slide, title, text_left, top + 0.22, text_width, 0.32, 14, theme["ink"], True)
    if body:
        _add_text(slide, body, text_left, top + 0.72, text_width, max(0.34, height - 0.88), 10, theme["muted"])


def _add_design_cover(pres, slide_data: Dict[str, Any], title: str, topic: str, theme: Dict[str, Any]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_design_background(s, theme)
    _add_design_kicker(s, "AI KNOWLEDGE DECK", theme, 0.86, 0.82, 2.25)
    _add_text(s, slide_data.get("title") or title, 0.84, 1.78, 8.6, 1.4, 42, theme["ink"], True)
    subtitle = str(slide_data.get("content") or slide_data.get("subtitle") or topic or "").strip()
    if subtitle:
        _add_text(s, subtitle, 0.9, 3.34, 7.8, 0.52, 17, theme["muted"])
    _add_text(s, datetime.now().strftime("%Y.%m"), 0.9, 6.35, 1.15, 0.24, 10, theme["muted"], True)
    panel = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(9.25), Inches(1.65), Inches(2.85), Inches(3.95))
    _set_shape_fill(panel, theme["surface2"], 5)
    _set_line(panel, theme["line"], 0.8)
    for i, label in enumerate(["认知", "生成", "决策", "协同"]):
        y = 2.05 + i * 0.78
        node = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9.68), Inches(y), Inches(0.34), Inches(0.34))
        _set_shape_fill(node, theme["accent"] if i % 2 == 0 else theme["accent2"])
        _add_text(s, label, 10.18, y + 0.04, 1.1, 0.18, 11, theme["ink"], True)


def _add_design_agenda(pres, slide_data: Dict[str, Any], theme: Dict[str, Any]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_design_background(s, theme)
    items = [_item_text(item) for item in _raw_items(slide_data) if _item_text(item)]
    _add_design_title(s, slide_data.get("title") or "目录", theme, "从结构到重点，快速建立阅读路径", "AGENDA")
    shown = items[:10] or ["背景与趋势", "核心能力", "典型场景", "落地路径"]
    cols = 2
    rows = (len(shown) + 1) // cols
    card_h = min(0.92, max(0.62, 4.45 / max(rows, 1)))
    for index, item in enumerate(shown):
        col = index % cols
        row = index // cols
        x = 0.92 + col * 6.0
        y = 2.35 + row * (card_h + 0.22)
        _add_design_card(s, x, y, 5.48, card_h, theme, item, "", f"{index + 1:02d}")


def _add_design_section(pres, slide_data: Dict[str, Any], index: int, theme: Dict[str, Any]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_design_background(s, theme)
    number = str(slide_data.get("chapter_number") or f"{index:02d}")
    _add_text(s, number, 0.92, 1.05, 2.0, 0.8, 44, theme["accent"], True)
    _add_text(s, slide_data.get("title") or "章节标题", 2.6, 1.22, 8.8, 0.72, 36, theme["ink"], True)
    desc = str(slide_data.get("content") or slide_data.get("subtitle") or "").strip()
    if desc:
        _add_text(s, desc, 2.65, 2.18, 7.8, 0.44, 16, theme["muted"])
    bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(2.65), Inches(3.08), Inches(4.4), Inches(0.09))
    _set_shape_fill(bar, theme["accent"])


def _add_design_bullets(pres, slide_data: Dict[str, Any], theme: Dict[str, Any]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_design_background(s, theme)
    _add_design_title(s, slide_data.get("title") or "核心要点", theme, str(slide_data.get("content") or ""), "KEY POINTS")
    items = [_item_text(item) for item in _raw_items(slide_data) if _item_text(item)]
    if not items:
        items = [str(slide_data.get("content") or "围绕主题提炼关键观点").strip()]
    for index, item in enumerate(items[:6]):
        y = 2.42 + index * 0.68
        _add_design_card(s, 0.96, y, 11.18, 0.52, theme, item, "", f"{index + 1:02d}", theme["accent"] if index % 2 == 0 else theme["accent2"])


def _add_design_cards(pres, slide_data: Dict[str, Any], theme: Dict[str, Any]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_design_background(s, theme)
    _add_design_title(s, slide_data.get("title") or "结构化分析", theme, str(slide_data.get("content") or ""), "FRAMEWORK")
    items = [_item_text(item) for item in _raw_items(slide_data) if _item_text(item)]
    if not items:
        items = ["关键观点", "支撑依据", "行动建议"]
    positions = [(0.9, 2.48), (4.78, 2.48), (8.66, 2.48), (0.9, 4.72), (4.78, 4.72), (8.66, 4.72)]
    for index, item in enumerate(items[:6]):
        x, y = positions[index]
        _add_design_card(s, x, y, 3.35, 1.48, theme, item, "", f"{index + 1:02d}")


def _add_design_timeline(pres, slide_data: Dict[str, Any], theme: Dict[str, Any]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_design_background(s, theme)
    _add_design_title(s, slide_data.get("title") or "发展时间线", theme, str(slide_data.get("content") or ""), "TIMELINE")
    items = _raw_items(slide_data)[:6]
    if not items:
        items = [{"label": "01", "text": "关键阶段"}]
    line = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.18), Inches(3.62), Inches(10.82), Inches(0.05))
    _set_shape_fill(line, theme["line"])
    step = 10.4 / max(len(items) - 1, 1)
    for index, item in enumerate(items):
        x = 1.05 + index * step
        y = 3.38
        node = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(0.52), Inches(0.52))
        _set_shape_fill(node, theme["accent"] if index % 2 == 0 else theme["accent2"])
        label = _item_label(item, index)
        text = _item_text(item)
        top = 2.28 if index % 2 == 0 else 4.22
        _add_text(s, label, max(0.25, x - 0.55), top, 1.58, 0.28, 13, theme["accent"], True, PP_ALIGN.CENTER)
        _add_text(s, text.replace(label, "", 1).strip(" ：:-") or text, max(0.18, x - 0.82), top + 0.42, 2.04, 0.58, 9, theme["muted"], False, PP_ALIGN.CENTER)


def _add_design_metrics(pres, slide_data: Dict[str, Any], theme: Dict[str, Any]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_design_background(s, theme)
    _add_design_title(s, slide_data.get("title") or "关键指标", theme, str(slide_data.get("content") or ""), "METRICS")
    metrics = _metric_values(slide_data, [_item_text(item) for item in _raw_items(slide_data)])
    positions = [(0.95, 2.62), (4.75, 2.62), (8.55, 2.62)]
    for index, metric in enumerate(metrics[:3]):
        x, y = positions[index]
        card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(3.2), Inches(2.62))
        _set_shape_fill(card, theme["surface"], 0)
        _set_line(card, theme["line"], 0.8)
        _add_text(s, metric["value"], x + 0.28, y + 0.48, 2.6, 0.62, 36, theme["accent"] if index != 1 else theme["accent2"], True, PP_ALIGN.CENTER)
        _add_text(s, metric["label"], x + 0.35, y + 1.42, 2.5, 0.42, 15, theme["ink"], True, PP_ALIGN.CENTER)
        _add_text(s, "核心观察指标", x + 0.35, y + 2.05, 2.5, 0.24, 9, theme["muted"], False, PP_ALIGN.CENTER)


def _add_design_process(pres, slide_data: Dict[str, Any], theme: Dict[str, Any]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_design_background(s, theme)
    _add_design_title(s, slide_data.get("title") or "流程路径", theme, str(slide_data.get("content") or ""), "PROCESS")
    steps = [_item_text(item) for item in _raw_items(slide_data) if _item_text(item)]
    if not steps:
        steps = ["明确目标", "准备数据", "试点验证", "规模化推广"]
    count = min(len(steps), 5)
    step_w = 10.6 / count
    for index, step_text in enumerate(steps[:count]):
        x = 0.96 + index * step_w
        card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(2.62), Inches(step_w - 0.25), Inches(2.18))
        _set_shape_fill(card, theme["surface"], 0)
        _set_line(card, theme["line"], 0.8)
        _add_text(s, f"{index + 1:02d}", x + 0.18, 2.9, 0.76, 0.28, 16, theme["accent"], True)
        _add_text(s, step_text, x + 0.18, 3.42, step_w - 0.62, 0.82, 13, theme["ink"], True)
        if index < count - 1:
            arrow = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + step_w - 0.32), Inches(3.48), Inches(0.42), Inches(0.28))
            _set_shape_fill(arrow, theme["accent"], 0)


def _add_design_comparison(pres, slide_data: Dict[str, Any], theme: Dict[str, Any]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_design_background(s, theme)
    _add_design_title(s, slide_data.get("title") or "对比分析", theme, str(slide_data.get("content") or ""), "COMPARISON")
    left = slide_data.get("left") or slide_data.get("before") or slide_data.get("left_bullets") or []
    right = slide_data.get("right") or slide_data.get("after") or slide_data.get("right_bullets") or []
    if not left and not right:
        chunks = _split_items([_item_text(item) for item in _raw_items(slide_data)], 2)
        left, right = chunks[0], chunks[1]
    _add_design_card(s, 0.95, 2.45, 5.38, 3.42, theme, str(slide_data.get("left_title") or slide_data.get("before_title") or "传统方式"), _list_text(left, "人工处理\n响应较慢\n难以规模化", 6), "A", theme["accent2"])
    _add_design_card(s, 6.8, 2.45, 5.38, 3.42, theme, str(slide_data.get("right_title") or slide_data.get("after_title") or "智能方式"), _list_text(right, "自动化执行\n实时反馈\n持续优化", 6), "B", theme["accent"])


def _add_design_quote(pres, slide_data: Dict[str, Any], theme: Dict[str, Any]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_design_background(s, theme)
    quote = str(slide_data.get("quote") or slide_data.get("content") or slide_data.get("title") or "").strip()
    attribution = str(slide_data.get("attribution") or slide_data.get("author") or "").strip()
    _add_text(s, "“", 0.88, 0.92, 1.0, 0.8, 60, theme["accent"], True)
    _add_text(s, quote, 1.45, 1.75, 9.9, 2.0, 28, theme["ink"], True, PP_ALIGN.CENTER)
    if attribution:
        _add_text(s, attribution, 3.55, 4.28, 6.1, 0.34, 13, theme["muted"], False, PP_ALIGN.CENTER)


def _add_design_table(pres, slide_data: Dict[str, Any], theme: Dict[str, Any]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_design_background(s, theme)
    _add_design_title(s, slide_data.get("title") or "数据分析", theme, str(slide_data.get("content") or ""), "DATA")
    rows = slide_data.get("table") or slide_data.get("rows") or []
    if not rows:
        rows = [["维度", "观察", "建议"], ["趋势", "持续增强", "保持投入"], ["风险", "需要治理", "建立边界"]]
    table_rows = min(len(rows), 6)
    table_cols = min(max(len(row) if isinstance(row, list) else 1 for row in rows), 4)
    table = s.shapes.add_table(table_rows, table_cols, Inches(1.02), Inches(2.5), Inches(11.05), Inches(3.35)).table
    for r in range(table_rows):
        row = rows[r] if isinstance(rows[r], list) else [rows[r]]
        for c in range(table_cols):
            cell = table.cell(r, c)
            cell.text = str(row[c] if c < len(row) else "")
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(theme["surface2"] if r == 0 else theme["surface"])
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.name = "Microsoft YaHei UI"
                    run.font.size = Pt(10 if r else 11)
                    run.font.bold = r == 0
                    run.font.color.rgb = _rgb(theme["ink"])


def _add_design_closing(pres, slide_data: Dict[str, Any], title: str, theme: Dict[str, Any]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_design_background(s, theme)
    _add_text(s, slide_data.get("title") or "谢谢", 2.4, 2.16, 8.5, 0.86, 44, theme["ink"], True, PP_ALIGN.CENTER)
    content = str(slide_data.get("content") or slide_data.get("subtitle") or "欢迎交流与讨论").strip()
    _add_text(s, content, 2.85, 3.32, 7.55, 0.42, 17, theme["muted"], False, PP_ALIGN.CENTER)
    bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(5.05), Inches(4.28), Inches(3.2), Inches(0.08))
    _set_shape_fill(bar, theme["accent"])


def _build_design_system_presentation(
    pres,
    title: str,
    topic: str,
    slides: Optional[List[Dict[str, Any]]],
    color_scheme: str,
    visual_style: str,
    theme: str,
) -> str:
    pres.slide_width = Inches(13.333)
    pres.slide_height = Inches(7.5)
    selected_theme_key = _normalize_design_theme_key(theme, visual_style)
    design_theme = DESIGN_SYSTEM_THEMES[selected_theme_key]
    source_slides = _normalize_premium_slides(title, topic, slides)

    for index, slide in enumerate(source_slides):
        slide_type = _design_slide_type(slide, index)
        if slide_type == "cover":
            _add_design_cover(pres, slide, title, topic, design_theme)
        elif slide_type == "agenda":
            _add_design_agenda(pres, slide, design_theme)
        elif slide_type == "section":
            _add_design_section(pres, slide, index, design_theme)
        elif slide_type == "timeline":
            _add_design_timeline(pres, slide, design_theme)
        elif slide_type == "metrics":
            _add_design_metrics(pres, slide, design_theme)
        elif slide_type == "process":
            _add_design_process(pres, slide, design_theme)
        elif slide_type == "comparison":
            _add_design_comparison(pres, slide, design_theme)
        elif slide_type == "quote":
            _add_design_quote(pres, slide, design_theme)
        elif slide_type == "table":
            _add_design_table(pres, slide, design_theme)
        elif slide_type in {"cards", "summary"}:
            _add_design_cards(pres, slide, design_theme)
        elif slide_type == "closing":
            _add_design_closing(pres, slide, title, design_theme)
        else:
            _add_design_bullets(pres, slide, design_theme)

    return selected_theme_key


def _build_template_planner_sequence(
    title: str,
    topic: str,
    slides: Optional[List[Dict[str, Any]]],
    visual_style: str,
    design_profile: str,
    layout_diversity: str,
) -> List[Dict[str, Any]]:
    source_slides = _normalize_premium_slides(title, topic, slides)
    sequence = []
    previous_template = None
    total = len(source_slides)

    for index, slide in enumerate(source_slides):
        template_id = _choose_planner_template(
            slide,
            index,
            total,
            visual_style,
            design_profile,
            layout_diversity,
            previous_template,
        )
        sequence.append({
            "template_id": template_id,
            "content": _planned_template_content(slide, index, total, title, topic, template_id),
            "images": slide.get("images") or slide.get("image_paths") or {},
        })
        previous_template = template_id

    return sequence


def _add_title_slide(pres, slide: Dict[str, Any], title: str, topic: str, theme: Dict[str, tuple]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_background(s, theme, dark=True)
    _add_pill(s, "AI PRESENTATION", 0.82, 0.72, 1.88, theme, dark=True)
    _add_text(s, slide.get("title") or title, 0.8, 1.8, 8.7, 1.6, 42, (255, 255, 255), True)
    _add_text(s, slide.get("content") or slide.get("subtitle") or topic, 0.86, 3.58, 7.1, 0.72, 18, (204, 226, 255))
    _add_text(s, datetime.now().strftime("%Y.%m"), 0.88, 6.55, 1.2, 0.25, 10, (173, 196, 230), True)
    line = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.84), Inches(5.25), Inches(3.1), Inches(0.08))
    _set_shape_fill(line, theme["accent"])
    panel = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(9.05), Inches(1.78), Inches(3.35), Inches(3.9))
    _set_shape_fill(panel, (255, 255, 255), 12)
    _add_text(s, "生成式 AI\n知识增强\n智能体协作\n业务自动化", 9.42, 2.35, 2.6, 2.25, 22, (255, 255, 255), True, PP_ALIGN.CENTER)


def _add_agenda_slide(pres, slide: Dict[str, Any], theme: Dict[str, tuple]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_background(s, theme)
    _add_pill(s, "目录 / Agenda", 0.75, 0.55, 1.72, theme)
    _add_text(s, slide.get("title") or "目录", 0.75, 1.03, 5.0, 0.68, 30, theme["ink"], True)
    items = _slide_items(slide) or ["背景与趋势", "核心能力", "典型场景", "落地路径"]
    shown_items = items[:10]
    cols = 2 if len(shown_items) <= 6 else 2
    rows = (len(shown_items) + cols - 1) // cols
    card_w = 5.55
    gap_x = 0.48
    gap_y = 0.22 if rows <= 3 else 0.14
    start_x = 0.82
    start_y = 1.92
    available_h = 5.1
    card_h = min(1.36, max(0.72, (available_h - gap_y * (rows - 1)) / max(rows, 1)))
    include_body = card_h >= 1.05 and len(shown_items) <= 6

    for index, item in enumerate(shown_items):
        row = index // cols
        col = index % cols
        x = start_x + col * (card_w + gap_x)
        y = start_y + row * (card_h + gap_y)
        body = "围绕该主题提炼关键问题、核心观点与行动建议。" if include_body else ""
        _add_card(s, x, y, card_w, card_h, theme, item, body, f"{index + 1:02d}")

    if len(items) > len(shown_items):
        _add_text(s, f"共 {len(items)} 个章节，本页展示前 {len(shown_items)} 项", 9.15, 6.95, 3.0, 0.22, 9, theme["muted"], False, PP_ALIGN.RIGHT)


def _looks_like_timeline(slide: Dict[str, Any], items: List[str]) -> bool:
    text = " ".join([str(slide.get("title") or ""), str(slide.get("content") or ""), *items])
    return bool(re.search(r"(历程|发展史|时间线|阶段|年代|\b\d{4}\b|\d{4}s|^\d{2,4}年)", text))


def _add_timeline_slide(pres, slide: Dict[str, Any], theme: Dict[str, tuple], items: List[str]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_background(s, theme)
    _add_text(s, slide.get("title") or "发展时间线", 0.75, 0.65, 9.8, 0.58, 28, theme["ink"], True)
    accent = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.75), Inches(1.32), Inches(1.52), Inches(0.08))
    _set_shape_fill(accent, theme["accent"])

    points = items[:6] or [str(slide.get("content") or "关键阶段")]
    line = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.15), Inches(3.3), Inches(11.0), Inches(0.07))
    _set_shape_fill(line, theme["soft"])
    step = 10.6 / max(len(points) - 1, 1)

    for index, item in enumerate(points):
        x = 1.05 + index * step
        circle = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(3.04), Inches(0.58), Inches(0.58))
        _set_shape_fill(circle, theme["primary"] if index % 2 == 0 else theme["accent"])
        _add_text(s, str(index + 1), x, 3.17, 0.58, 0.18, 8, (255, 255, 255), True, PP_ALIGN.CENTER)
        year_match = re.search(r"(\d{4}s?|\d{2,4}年|[一二三四五六七八九十]+阶段)", item)
        label = year_match.group(1) if year_match else f"阶段 {index + 1}"
        detail = item.replace(label, "", 1).strip(" ：:-–—")
        top = 1.78 if index % 2 == 0 else 4.05
        _add_text(s, label, max(0.45, x - 0.55), top, 1.65, 0.32, 13, theme["primary"], True, PP_ALIGN.CENTER)
        _add_text(s, detail or item, max(0.25, x - 0.85), top + 0.45, 2.18, 0.82, 10, theme["muted"], False, PP_ALIGN.CENTER)


def _add_bullets_slide(pres, slide: Dict[str, Any], theme: Dict[str, tuple], variant: str = "list"):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_background(s, theme)
    _add_text(s, slide.get("title") or "核心要点", 0.75, 0.65, 9.8, 0.58, 28, theme["ink"], True)
    accent = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.75), Inches(1.32), Inches(1.52), Inches(0.08))
    _set_shape_fill(accent, theme["accent"])
    items = _slide_items(slide)
    if not items:
        content = str(slide.get("content") or slide.get("subtitle") or "请补充要点").strip()
        items = [content]

    if variant == "grid":
        positions = [(0.82, 1.85), (6.86, 1.85), (0.82, 4.05), (6.86, 4.05)]
        for index, item in enumerate(items[:4]):
            x, y = positions[index]
            _add_card(s, x, y, 5.55, 1.65, theme, item, "", f"{index + 1:02d}")
        return

    if variant == "spotlight":
        panel = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.85), Inches(1.82), Inches(4.0), Inches(4.7))
        _set_shape_fill(panel, theme["primary"])
        _add_text(s, "KEY\nPOINTS", 1.2, 2.35, 3.28, 1.2, 34, (255, 255, 255), True, PP_ALIGN.CENTER)
        _add_text(s, items[0], 1.2, 4.08, 3.25, 1.25, 18, (222, 239, 255), True, PP_ALIGN.CENTER)
        for index, item in enumerate(items[1:5]):
            y = 1.9 + index * 1.05
            _add_card(s, 5.35, y, 6.8, 0.82, theme, item, "", None)
        return

    for index, item in enumerate(items[:5]):
        y = 1.82 + index * 0.95
        dot = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.94), Inches(y + 0.08), Inches(0.38), Inches(0.38))
        _set_shape_fill(dot, theme["accent"])
        _add_text(s, str(index + 1), 0.94, y + 0.17, 0.38, 0.16, 7, (255, 255, 255), True, PP_ALIGN.CENTER)
        card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.5), Inches(y), Inches(10.75), Inches(0.68))
        _set_shape_fill(card, theme["card"])
        _set_line(card, (226, 232, 240), 0.6)
        _add_text(s, item, 1.82, y + 0.17, 9.9, 0.28, 15, theme["ink"], False)


def _add_two_column_slide(pres, slide: Dict[str, Any], theme: Dict[str, tuple]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_background(s, theme)
    _add_text(s, slide.get("title") or "对比分析", 0.75, 0.62, 10.5, 0.58, 28, theme["ink"], True)
    left_items = slide.get("left") or slide.get("left_bullets") or []
    right_items = slide.get("right") or slide.get("right_bullets") or []
    left_body = "\n".join([str(item) for item in left_items[:5]]) or str(slide.get("left_content") or "")
    right_body = "\n".join([str(item) for item in right_items[:5]]) or str(slide.get("right_content") or "")
    _add_card(s, 0.82, 1.78, 5.65, 4.7, theme, slide.get("left_title") or "机会", left_body)
    _add_card(s, 6.86, 1.78, 5.65, 4.7, theme, slide.get("right_title") or "挑战", right_body)
    left_bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.82), Inches(1.78), Inches(0.12), Inches(4.7))
    _set_shape_fill(left_bar, theme["accent"])
    right_bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.86), Inches(1.78), Inches(0.12), Inches(4.7))
    _set_shape_fill(right_bar, theme["accent2"])


def _add_closing_slide(pres, slide: Dict[str, Any], theme: Dict[str, tuple]):
    s = pres.slides.add_slide(pres.slide_layouts[6])
    _add_background(s, theme, dark=True)
    _add_text(s, slide.get("title") or "谢谢", 3.0, 2.35, 7.35, 0.95, 44, (255, 255, 255), True, PP_ALIGN.CENTER)
    _add_text(s, slide.get("content") or slide.get("subtitle") or "欢迎交流与讨论", 3.1, 3.45, 7.1, 0.42, 18, (202, 225, 255), False, PP_ALIGN.CENTER)
    line = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(5.05), Inches(4.35), Inches(3.2), Inches(0.08))
    _set_shape_fill(line, theme["accent"])


def _derive_agenda_items(slides: List[Dict[str, Any]]) -> List[str]:
    items = []
    for slide in slides:
        slide_type = str(slide.get("type") or slide.get("layout") or "bullets").strip().lower()
        if slide_type in {"title", "cover", "agenda", "toc", "contents", "closing", "thanks", "thank_you"}:
            continue
        title = str(slide.get("title") or "").strip()
        if title and title not in items:
            items.append(title)
    return items


def _has_agenda(slides: List[Dict[str, Any]]) -> bool:
    return any(str(slide.get("type") or slide.get("layout") or "").strip().lower() in {"agenda", "toc", "contents"} for slide in slides)


def _normalize_premium_slides(title: str, topic: str, slides: Optional[List[Dict[str, Any]]]) -> List[Dict[str, Any]]:
    source = [dict(slide) for slide in (slides or _default_slides(title, topic))]
    derived_agenda = _derive_agenda_items(source)

    if not _has_agenda(source) and len(derived_agenda) >= 3:
        insert_at = 1 if source else 0
        source.insert(insert_at, {
            "type": "agenda",
            "title": "目录",
            "bullets": derived_agenda,
        })
        return source

    if len(source) > 6 and derived_agenda:
        for slide in source:
            slide_type = str(slide.get("type") or slide.get("layout") or "").strip().lower()
            if slide_type in {"agenda", "toc", "contents"}:
                agenda_items = _slide_items(slide)
                if len(agenda_items) < min(len(derived_agenda), 8):
                    slide["bullets"] = derived_agenda
                break
    return source


def _build_premium_presentation(pres, title: str, topic: str, slides: Optional[List[Dict[str, Any]]], color_scheme: str, visual_style: str):
    pres.slide_width = Inches(13.333)
    pres.slide_height = Inches(7.5)
    selected_style = _normalize_visual_style(visual_style, title, topic, slides)
    theme = _theme_for_style(color_scheme, selected_style)
    source_slides = _normalize_premium_slides(title, topic, slides)
    variants = ["list", "grid", "spotlight"]

    for index, slide in enumerate(source_slides):
        slide_type = str(slide.get("type") or slide.get("layout") or "bullets").strip().lower()
        if index == 0 or slide_type in {"title", "cover"}:
            _add_title_slide(pres, slide, title, topic, theme)
        elif slide_type in {"agenda", "toc", "contents"}:
            _add_agenda_slide(pres, slide, theme)
        elif slide_type in {"two-column", "two_column", "columns"}:
            _add_two_column_slide(pres, slide, theme)
        elif slide_type in {"closing", "thanks", "thank_you"}:
            _add_closing_slide(pres, slide, theme)
        else:
            items = _slide_items(slide)
            if selected_style == "timeline_blue" and _looks_like_timeline(slide, items):
                _add_timeline_slide(pres, slide, theme, items)
            else:
                _add_bullets_slide(pres, slide, theme, variants[index % len(variants)])


def _strip_markdown_code_fence(text: str) -> str:
    match = re.search(r"```(?:json)?\s*([\s\S]*?)```", text, re.IGNORECASE)
    return match.group(1).strip() if match else text.strip()


def _extract_balanced_json_object(text: str) -> str:
    start = text.find("{")
    if start < 0:
        return text

    depth = 0
    in_string = False
    string_quote = ""
    escaped = False

    for index in range(start, len(text)):
        char = text[index]
        if in_string:
            if escaped:
                escaped = False
            elif char == "\\":
                escaped = True
            elif char == string_quote:
                in_string = False
            continue

        if char in {"'", '"'}:
            in_string = True
            string_quote = char
        elif char == "{":
            depth += 1
        elif char == "}":
            depth -= 1
            if depth == 0:
                return text[start:index + 1]

    return text[start:]


def _escape_control_chars_inside_json_strings(text: str) -> str:
    result = []
    in_string = False
    escaped = False

    for char in text:
        if in_string:
            if escaped:
                result.append(char)
                escaped = False
            elif char == "\\":
                result.append(char)
                escaped = True
            elif char == '"':
                result.append(char)
                in_string = False
            elif char == "\n":
                result.append("\\n")
            elif char == "\r":
                result.append("\\r")
            elif char == "\t":
                result.append("\\t")
            else:
                result.append(char)
        else:
            result.append(char)
            if char == '"':
                in_string = True

    return "".join(result)


def _repair_json_like_text(text: str) -> str:
    repaired = text.strip()
    repaired = repaired.replace("“", '"').replace("”", '"').replace("‘", "'").replace("’", "'")
    repaired = re.sub(r",\s*([}\]])", r"\1", repaired)
    repaired = _escape_control_chars_inside_json_strings(repaired)
    return repaired


def _try_parse_object_text(text: str) -> Dict[str, Any]:
    candidates = []
    base = _strip_markdown_code_fence(text)
    candidates.append(base)
    candidates.append(_extract_balanced_json_object(base))
    candidates.extend([_repair_json_like_text(candidate) for candidate in list(candidates)])

    seen = set()
    errors = []
    for candidate in candidates:
        if not candidate or candidate in seen:
            continue
        seen.add(candidate)

        try:
            parsed = json.loads(candidate)
            if isinstance(parsed, dict):
                return parsed
        except Exception as exc:
            errors.append(str(exc))

        try:
            parsed = ast.literal_eval(candidate)
            if isinstance(parsed, dict):
                return parsed
        except Exception as exc:
            errors.append(str(exc))

    raise ValueError(errors[0] if errors else "input is not a JSON object")


def _decode_json_string_value(raw_value: str) -> str:
    try:
        return json.loads(f'"{raw_value}"')
    except Exception:
        return raw_value


def _extract_loose_field(text: str, key: str) -> Optional[str]:
    double_match = re.search(rf'"{re.escape(key)}"\s*:\s*"((?:\\.|[^"\\])*)"', text)
    if double_match:
        return _decode_json_string_value(double_match.group(1))

    single_match = re.search(rf"'{re.escape(key)}'\s*:\s*'((?:\\.|[^'\\])*)'", text)
    if single_match:
        return single_match.group(1)

    return None


def _loose_input_fallback(text: str) -> Dict[str, Any]:
    title = _extract_loose_field(text, "title")
    topic = _extract_loose_field(text, "topic")
    filename = _extract_loose_field(text, "filename")
    visual_style = _extract_loose_field(text, "visual_style")
    layout_engine = _extract_loose_field(text, "layout_engine")
    design_profile = _extract_loose_field(text, "design_profile")
    layout_diversity = _extract_loose_field(text, "layout_diversity")
    theme = _extract_loose_field(text, "theme")

    if not title:
        return {}

    return {
        "title": title,
        "topic": topic or text[:1200],
        "filename": filename,
        "visual_style": visual_style or "auto",
        "layout_engine": layout_engine or "design_system",
        "design_profile": design_profile or "auto",
        "layout_diversity": layout_diversity or "high",
        "theme": theme or "dark_tech",
    }


def _decode_wrapped_input(input_payload: Any) -> Dict[str, Any]:
    if input_payload is None:
        return {}
    if isinstance(input_payload, dict):
        return dict(input_payload)
    if isinstance(input_payload, str):
        text = input_payload.strip()
        if not text:
            return {}
        try:
            return _try_parse_object_text(text)
        except ValueError as exc:
            fallback = _loose_input_fallback(text)
            if fallback:
                return fallback
            raise ValueError(f"input must be a JSON object string: {exc}") from exc
    raise ValueError("input must be a JSON object or a JSON object string")


def _normalize_generate_args(
    input_payload: Any,
    title: Optional[str],
    topic: str,
    language: str,
    user_id: Optional[str],
    filename: Optional[str],
    slides: Optional[List[Dict[str, Any]]],
    presentation_id: Optional[str],
    color_scheme: str,
    visual_style: str,
    layout_engine: str,
    design_profile: str,
    layout_diversity: str,
    theme: str,
    keep_local: bool,
) -> Dict[str, Any]:
    data = _decode_wrapped_input(input_payload)

    if title is not None:
        data["title"] = title
    if topic:
        data["topic"] = topic
    if language != "zh-CN":
        data["language"] = language
    if user_id is not None:
        data["user_id"] = user_id
    if filename is not None:
        data["filename"] = filename
    if slides is not None:
        data["slides"] = slides
    if presentation_id is not None:
        data["presentation_id"] = presentation_id
    if color_scheme != "modern_blue":
        data["color_scheme"] = color_scheme
    if visual_style != "auto":
        data["visual_style"] = visual_style
    if layout_engine != "design_system":
        data["layout_engine"] = layout_engine
    if design_profile != "auto":
        data["design_profile"] = design_profile
    if layout_diversity != "high":
        data["layout_diversity"] = layout_diversity
    if theme != "dark_tech":
        data["theme"] = theme
    if keep_local:
        data["keep_local"] = keep_local

    if not data.get("title"):
        raise ValueError("title is required. Pass it as a top-level argument or inside input JSON.")

    data.setdefault("topic", "")
    data.setdefault("language", "zh-CN")
    data.setdefault("user_id", None)
    data.setdefault("filename", None)
    data.setdefault("slides", None)
    data.setdefault("presentation_id", None)
    data.setdefault("color_scheme", "modern_blue")
    data.setdefault("visual_style", "auto")
    data.setdefault("layout_engine", "design_system")
    data.setdefault("design_profile", "auto")
    data.setdefault("layout_diversity", "high")
    data.setdefault("theme", "dark_tech")
    data.setdefault("keep_local", False)
    return data


def _bullet_text(items: Optional[List[Any]], fallback: str = "") -> str:
    if not items:
        return fallback
    lines = []
    for item in items:
        text = str(item).strip()
        if text:
            lines.append(f"- {text}")
    return "\n".join(lines) if lines else fallback


def _default_slides(title: str, topic: str) -> List[Dict[str, Any]]:
    return [
        {"type": "title", "title": title, "content": topic or "围绕主题、场景和落地路径展开"},
        {"type": "agenda", "title": "目录", "bullets": ["背景与趋势", "核心能力", "典型场景", "落地路径"]},
        {"type": "bullets", "title": "背景与趋势", "bullets": [f"主题：{topic or title}", "技术能力正在从单点工具走向流程协同", "企业更关注可控、可评估、可复用的落地方案"]},
        {"type": "bullets", "title": "落地路径", "bullets": ["明确业务目标", "设计数据与工具边界", "小步试点并持续评估", "沉淀标准化工作流"]},
        {"type": "closing", "title": "谢谢", "content": "欢迎交流与讨论"},
    ]


def _slide_to_template(slide: Dict[str, Any], index: int, title: str) -> Dict[str, Any]:
    slide_type = str(slide.get("type") or slide.get("layout") or "bullets").strip().lower()
    slide_title = str(slide.get("title") or f"{title} - {index + 1}").strip()
    subtitle = str(slide.get("subtitle") or slide.get("content") or "").strip()
    bullets = slide.get("bullets") or slide.get("items")

    if slide_type in {"title", "cover"}:
        return {
            "template_id": "title_slide",
            "content": {
                "title": slide_title,
                "subtitle": subtitle,
                "author": str(slide.get("author") or "").strip(),
            },
        }

    if slide_type in {"agenda", "toc", "contents"}:
        return {
            "template_id": "agenda_slide",
            "content": {
                "agenda_items": _bullet_text(bullets, subtitle),
            },
        }

    if slide_type in {"two-column", "two_column", "columns"}:
        left = slide.get("left") or slide.get("left_bullets") or []
        right = slide.get("right") or slide.get("right_bullets") or []
        return {
            "template_id": "two_column_text",
            "content": {
                "title": slide_title,
                "content_left": _bullet_text(left, str(slide.get("left_content") or "")),
                "content_right": _bullet_text(right, str(slide.get("right_content") or "")),
            },
        }

    if slide_type in {"closing", "thanks", "thank_you"}:
        return {
            "template_id": "thank_you_slide",
            "content": {
                "contact": subtitle or slide_title,
            },
        }

    return {
        "template_id": "text_with_image",
        "content": {
            "title": slide_title,
            "content": _bullet_text(bullets, subtitle),
        },
    }


def _build_template_sequence(title: str, topic: str, slides: Optional[List[Dict[str, Any]]]) -> List[Dict[str, Any]]:
    source_slides = slides or _default_slides(title, topic)
    return [_slide_to_template(slide, index, title) for index, slide in enumerate(source_slides)]


ARTIFACT_MANIFEST_FILENAME = "artifact.json"
ARTIFACT_ID_PATTERN = re.compile(r"^pptx_[0-9]{8}_[a-f0-9]{12}$")


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")


def _new_artifact_id(run_id: str) -> str:
    return f"pptx_{datetime.now(timezone.utc).strftime('%Y%m%d')}_{run_id[:12]}"


def _artifact_settings() -> Dict[str, Any]:
    env = load_env_files()
    return {
        "work_dir": env.get("PPTX_MINIO_WORK_DIR") or os.path.join(tempfile.gettempdir(), "pptx-minio-runs"),
        "cleanup_local": parse_bool(env.get("PPTX_CLEANUP_LOCAL") or env.get("PPTX_MINIO_CLEANUP"), True),
    }


def _validate_artifact_id(artifact_id: Optional[str]) -> str:
    value = str(artifact_id or "").strip()
    if not ARTIFACT_ID_PATTERN.match(value):
        raise ValueError("artifact_id is invalid or missing")
    return value


def _artifact_dir(artifact_id: str, settings: Optional[Dict[str, Any]] = None) -> str:
    checked_id = _validate_artifact_id(artifact_id)
    current_settings = settings or _artifact_settings()
    root = os.path.abspath(current_settings["work_dir"])
    target = os.path.abspath(os.path.join(root, checked_id))
    try:
        if os.path.commonpath([root, target]) != root:
            raise ValueError("artifact path escapes PPTX work directory")
    except ValueError as exc:
        raise ValueError("artifact path is invalid") from exc
    return target


def _manifest_path(artifact_id: str, settings: Optional[Dict[str, Any]] = None) -> str:
    return os.path.join(_artifact_dir(artifact_id, settings), ARTIFACT_MANIFEST_FILENAME)


def _write_artifact_manifest(manifest: Dict[str, Any], settings: Optional[Dict[str, Any]] = None) -> None:
    artifact_id = _validate_artifact_id(manifest.get("artifact_id"))
    run_dir = _artifact_dir(artifact_id, settings)
    os.makedirs(run_dir, exist_ok=True)
    with open(_manifest_path(artifact_id, settings), "w", encoding="utf-8") as file_obj:
        json.dump(manifest, file_obj, ensure_ascii=False, indent=2)


def _read_artifact_manifest(artifact_id: str, settings: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    checked_id = _validate_artifact_id(artifact_id)
    path = _manifest_path(checked_id, settings)
    if not os.path.isfile(path):
        raise FileNotFoundError(f"PPTX artifact '{checked_id}' was not found or was already cleaned up")
    with open(path, "r", encoding="utf-8") as file_obj:
        manifest = json.load(file_obj)
    manifest["artifact_id"] = checked_id
    return manifest


def _delete_artifact_dir(artifact_id: str, settings: Optional[Dict[str, Any]] = None) -> bool:
    checked_id = _validate_artifact_id(artifact_id)
    current_settings = settings or _artifact_settings()
    run_dir = _artifact_dir(checked_id, current_settings)
    if not os.path.isdir(run_dir):
        return False
    shutil.rmtree(run_dir, ignore_errors=False)
    return True


def _coerce_bool(value: Any, default: bool = False) -> bool:
    if isinstance(value, bool):
        return value
    if value is None:
        return default
    return parse_bool(str(value), default)


def _artifact_public_info(manifest: Dict[str, Any], include_local_path: bool = False) -> Dict[str, Any]:
    local_path = manifest.get("local_path") or ""
    exists = bool(local_path and os.path.isfile(local_path))
    result = {
        "artifact_id": manifest.get("artifact_id"),
        "run_id": manifest.get("run_id"),
        "filename": manifest.get("filename"),
        "slide_count": manifest.get("slide_count"),
        "status": manifest.get("status", "generated"),
        "presentation_id": manifest.get("presentation_id"),
        "language": manifest.get("language", "zh-CN"),
        "visual_style": manifest.get("visual_style", "auto"),
        "layout_engine": manifest.get("layout_engine", "design_system"),
        "theme": manifest.get("theme", "dark_tech"),
        "design_profile": manifest.get("design_profile", "auto"),
        "layout_diversity": manifest.get("layout_diversity", "high"),
        "created_at": manifest.get("created_at"),
        "exists": exists,
    }
    if exists:
        result["file_size"] = os.path.getsize(local_path)
    if include_local_path:
        result["local_path"] = local_path
    for key in ["download_url", "object_key", "bucket", "expires_at", "uploaded_at", "mime_type"]:
        if manifest.get(key):
            result[key] = manifest[key]
    return result


def _normalize_artifact_tool_args(
    input_payload: Any,
    artifact_id: Optional[str],
    user_id: Optional[str] = None,
    filename: Optional[str] = None,
    keep_local: bool = False,
    include_local_path: bool = False,
) -> Dict[str, Any]:
    data = _decode_wrapped_input(input_payload)
    if artifact_id is not None:
        data["artifact_id"] = artifact_id
    if user_id is not None:
        data["user_id"] = user_id
    if filename is not None:
        data["filename"] = filename
    if keep_local:
        data["keep_local"] = keep_local
    if include_local_path:
        data["include_local_path"] = include_local_path
    if not data.get("artifact_id"):
        raise ValueError("artifact_id is required")
    data["artifact_id"] = _validate_artifact_id(data.get("artifact_id"))
    data["keep_local"] = _coerce_bool(data.get("keep_local"), False)
    data["include_local_path"] = _coerce_bool(data.get("include_local_path"), False)
    return data


def register_minio_upload_tools(app: FastMCP, presentations: Dict, get_current_presentation_id):
    """Register split PPTX artifact and MinIO upload tools."""

    def _create_pptx_artifact_impl(
        input_payload: Optional[Any] = None,
        title: Optional[str] = None,
        topic: str = "",
        language: str = "zh-CN",
        user_id: Optional[str] = None,
        filename: Optional[str] = None,
        slides: Optional[List[Dict[str, Any]]] = None,
        presentation_id: Optional[str] = None,
        color_scheme: str = "modern_blue",
        visual_style: str = "auto",
        layout_engine: str = "design_system",
        theme: str = "dark_tech",
        design_profile: str = "auto",
        layout_diversity: str = "high",
        include_local_path: bool = False,
    ) -> Dict[str, Any]:
        args = _normalize_generate_args(
            input_payload,
            title,
            topic,
            language,
            user_id,
            filename,
            slides,
            presentation_id,
            color_scheme,
            visual_style,
            layout_engine,
            design_profile,
            layout_diversity,
            theme,
            True,
        )
        title = args["title"]
        topic = args["topic"]
        language = args["language"]
        user_id = args["user_id"]
        filename = args["filename"]
        slides = args["slides"]
        presentation_id = args["presentation_id"]
        color_scheme = args["color_scheme"]
        visual_style = args["visual_style"]
        layout_engine = args["layout_engine"]
        design_profile = args["design_profile"]
        layout_diversity = args["layout_diversity"]
        theme = args["theme"]

        if slides is not None and not isinstance(slides, list):
            raise ValueError("slides must be a list of slide objects")

        run_id = uuid.uuid4().hex
        artifact_id = _new_artifact_id(run_id)
        settings = _artifact_settings()
        run_dir = _artifact_dir(artifact_id, settings)
        safe_filename = ensure_pptx_filename(filename, title)
        local_path = os.path.join(run_dir, safe_filename)
        generated_presentation_id = None
        selected_visual_style = visual_style
        selected_layout_engine = _normalize_layout_engine(layout_engine, visual_style)

        try:
            os.makedirs(run_dir, exist_ok=True)
            pres_id = presentation_id if presentation_id is not None else get_current_presentation_id()

            if presentation_id:
                if pres_id not in presentations:
                    raise ValueError(f"Presentation '{presentation_id}' not found")
                pres = presentations[pres_id]
            else:
                pres = ppt_utils.create_presentation()
                generated_presentation_id = f"minio_{run_id}"
                presentations[generated_presentation_id] = pres
                ppt_utils.set_core_properties(
                    pres,
                    title=title,
                    subject=topic or title,
                    author=sanitize_path_part(user_id, "AI Agent"),
                    keywords=f"pptx,minio,{language}",
                    comments="Generated by pptx-minio-mcp using Office-PowerPoint-MCP-Server",
                )
                if selected_layout_engine == "design_system":
                    selected_visual_style = _normalize_visual_style(visual_style, title, topic, slides)
                    theme = _build_design_system_presentation(
                        pres,
                        title,
                        topic,
                        slides,
                        color_scheme,
                        selected_visual_style,
                        theme,
                    )
                elif selected_layout_engine == "premium_simple":
                    selected_visual_style = _normalize_visual_style(visual_style, title, topic, slides)
                    _build_premium_presentation(pres, title, topic, slides, color_scheme, selected_visual_style)
                else:
                    if selected_layout_engine == "classic_template":
                        template_sequence = _build_template_sequence(title, topic, slides)
                    else:
                        selected_visual_style = _normalize_visual_style(visual_style, title, topic, slides)
                        template_sequence = _build_template_planner_sequence(
                            title,
                            topic,
                            slides,
                            selected_visual_style,
                            design_profile,
                            layout_diversity,
                        )
                    generation_result = template_utils.create_presentation_from_template_sequence(
                        pres,
                        template_sequence,
                        color_scheme,
                    )
                    if not generation_result.get("success", False):
                        raise RuntimeError(f"Failed to generate presentation from templates: {generation_result}")

            ppt_utils.save_presentation(pres, local_path)
            manifest = {
                "artifact_id": artifact_id,
                "run_id": run_id,
                "status": "generated",
                "local_path": local_path,
                "filename": safe_filename,
                "title": title,
                "topic": topic,
                "language": language,
                "user_id": user_id,
                "slide_count": len(pres.slides),
                "presentation_id": presentation_id or generated_presentation_id,
                "visual_style": selected_visual_style,
                "layout_engine": selected_layout_engine,
                "theme": theme,
                "design_profile": design_profile,
                "layout_diversity": layout_diversity,
                "created_at": _utc_now_iso(),
            }
            _write_artifact_manifest(manifest, settings)
            return _artifact_public_info(manifest, include_local_path=include_local_path)
        except Exception:
            if os.path.isdir(run_dir):
                shutil.rmtree(run_dir, ignore_errors=True)
            raise

    def _upload_pptx_artifact_impl(
        input_payload: Optional[Any] = None,
        artifact_id: Optional[str] = None,
        user_id: Optional[str] = None,
        filename: Optional[str] = None,
        keep_local: bool = False,
    ) -> Dict[str, Any]:
        args = _normalize_artifact_tool_args(input_payload, artifact_id, user_id, filename, keep_local)
        artifact_id = args["artifact_id"]
        settings = _artifact_settings()
        manifest = _read_artifact_manifest(artifact_id, settings)
        local_path = manifest.get("local_path") or ""
        if not os.path.isfile(local_path):
            raise FileNotFoundError(f"PPTX artifact '{artifact_id}' file is missing or already cleaned up")

        config = load_minio_config()
        safe_filename = ensure_pptx_filename(args.get("filename") or manifest.get("filename"), manifest.get("title"))
        upload_user_id = args.get("user_id") if args.get("user_id") is not None else manifest.get("user_id")
        object_key = build_object_key(
            user_id=upload_user_id,
            filename=safe_filename,
            object_prefix=config.object_prefix,
            run_id=artifact_id,
            now=datetime.now(timezone.utc),
        )
        upload_result = upload_pptx_and_presign(local_path, object_key, config, safe_filename)
        manifest.update({
            **upload_result,
            "status": "uploaded",
            "filename": safe_filename,
            "user_id": upload_user_id,
            "uploaded_at": _utc_now_iso(),
        })
        _write_artifact_manifest(manifest, settings)

        result = {
            **upload_result,
            "artifact_id": artifact_id,
            "run_id": manifest.get("run_id"),
            "filename": safe_filename,
            "slide_count": manifest.get("slide_count"),
            "presentation_id": manifest.get("presentation_id"),
            "language": manifest.get("language", "zh-CN"),
            "visual_style": manifest.get("visual_style", "auto"),
            "layout_engine": manifest.get("layout_engine", "design_system"),
            "theme": manifest.get("theme", "dark_tech"),
            "design_profile": manifest.get("design_profile", "auto"),
            "layout_diversity": manifest.get("layout_diversity", "high"),
            "status": "uploaded",
        }

        if args.get("keep_local"):
            result["local_path"] = local_path
            result["local_cleaned"] = False
        elif config.cleanup_local:
            try:
                result["local_cleaned"] = _delete_artifact_dir(artifact_id, settings)
            except Exception as cleanup_exc:
                result["local_cleaned"] = False
                result["cleanup_error"] = str(cleanup_exc)
        else:
            result["local_cleaned"] = False
        return result

    @app.tool(
        annotations=ToolAnnotations(
            title="Create PPTX Artifact",
            destructiveHint=False,
        ),
    )
    def create_pptx_artifact(
        input: Optional[Any] = None,
        title: Optional[str] = None,
        topic: str = "",
        language: str = "zh-CN",
        user_id: Optional[str] = None,
        filename: Optional[str] = None,
        slides: Optional[List[Dict[str, Any]]] = None,
        presentation_id: Optional[str] = None,
        color_scheme: str = "modern_blue",
        visual_style: str = "auto",
        layout_engine: str = "design_system",
        theme: str = "dark_tech",
        design_profile: str = "auto",
        layout_diversity: str = "high",
        include_local_path: bool = False,
    ) -> Dict:
        """Generate a PPTX into an isolated local artifact and return artifact_id."""
        try:
            return _create_pptx_artifact_impl(
                input,
                title,
                topic,
                language,
                user_id,
                filename,
                slides,
                presentation_id,
                color_scheme,
                visual_style,
                layout_engine,
                theme,
                design_profile,
                layout_diversity,
                include_local_path,
            )
        except Exception as exc:
            return {"error": str(exc), "status": "generate_failed"}

    @app.tool(
        annotations=ToolAnnotations(
            title="Upload PPTX Artifact to MinIO",
            destructiveHint=True,
        ),
    )
    def upload_pptx_artifact_to_minio(
        input: Optional[Any] = None,
        artifact_id: Optional[str] = None,
        user_id: Optional[str] = None,
        filename: Optional[str] = None,
        keep_local: bool = False,
    ) -> Dict:
        """Upload a previously generated PPTX artifact to MinIO and return a download URL."""
        try:
            return _upload_pptx_artifact_impl(input, artifact_id, user_id, filename, keep_local)
        except Exception as exc:
            error_result = {"error": str(exc), "status": "upload_failed"}
            if artifact_id:
                error_result["artifact_id"] = artifact_id
            return error_result

    @app.tool(
        annotations=ToolAnnotations(
            title="Get PPTX Artifact Info",
            destructiveHint=False,
        ),
    )
    def get_pptx_artifact_info(
        input: Optional[Any] = None,
        artifact_id: Optional[str] = None,
        include_local_path: bool = False,
    ) -> Dict:
        """Return status and metadata for a local PPTX artifact."""
        try:
            args = _normalize_artifact_tool_args(
                input,
                artifact_id,
                include_local_path=include_local_path,
            )
            manifest = _read_artifact_manifest(args["artifact_id"])
            return _artifact_public_info(manifest, include_local_path=args.get("include_local_path", False))
        except Exception as exc:
            return {"error": str(exc), "status": "not_found"}

    @app.tool(
        annotations=ToolAnnotations(
            title="Cleanup PPTX Artifact",
            destructiveHint=True,
        ),
    )
    def cleanup_pptx_artifact(
        input: Optional[Any] = None,
        artifact_id: Optional[str] = None,
    ) -> Dict:
        """Delete a generated local PPTX artifact directory."""
        try:
            args = _normalize_artifact_tool_args(input, artifact_id)
            deleted = _delete_artifact_dir(args["artifact_id"])
            return {
                "artifact_id": args["artifact_id"],
                "deleted": deleted,
                "status": "deleted" if deleted else "not_found",
            }
        except Exception as exc:
            return {"error": str(exc), "status": "cleanup_failed"}

    @app.tool(
        annotations=ToolAnnotations(
            title="Generate PPTX and Upload to MinIO",
            destructiveHint=True,
        ),
    )
    def generate_pptx_upload_minio(
        input: Optional[Any] = None,
        title: Optional[str] = None,
        topic: str = "",
        language: str = "zh-CN",
        user_id: Optional[str] = None,
        filename: Optional[str] = None,
        slides: Optional[List[Dict[str, Any]]] = None,
        presentation_id: Optional[str] = None,
        color_scheme: str = "modern_blue",
        visual_style: str = "auto",
        layout_engine: str = "design_system",
        theme: str = "dark_tech",
        design_profile: str = "auto",
        layout_diversity: str = "high",
        keep_local: bool = False,
    ) -> Dict:
        """
        Compatibility wrapper: generate a PPTX artifact, upload it, then clean up local files by default.
        """
        artifact_id = None
        try:
            artifact_result = _create_pptx_artifact_impl(
                input,
                title,
                topic,
                language,
                user_id,
                filename,
                slides,
                presentation_id,
                color_scheme,
                visual_style,
                layout_engine,
                theme,
                design_profile,
                layout_diversity,
                include_local_path=keep_local,
            )
            artifact_id = artifact_result["artifact_id"]
            upload_result = _upload_pptx_artifact_impl(
                artifact_id=artifact_id,
                keep_local=keep_local,
            )
            result = {
                **upload_result,
                "artifact_id": artifact_id,
                "presentation_id": artifact_result.get("presentation_id"),
                "language": artifact_result.get("language", language),
                "visual_style": artifact_result.get("visual_style", visual_style),
                "layout_engine": artifact_result.get("layout_engine", layout_engine),
                "theme": artifact_result.get("theme", theme),
                "design_profile": artifact_result.get("design_profile", design_profile),
                "layout_diversity": artifact_result.get("layout_diversity", layout_diversity),
                "slide_count": artifact_result.get("slide_count"),
            }
            if keep_local and artifact_result.get("local_path"):
                result["local_path"] = artifact_result["local_path"]
            return result
        except Exception as exc:
            result = {
                "error": str(exc),
                "status": "generated_upload_failed" if artifact_id else "generate_failed",
            }
            if artifact_id:
                result["artifact_id"] = artifact_id
            return result
