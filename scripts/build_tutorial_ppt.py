#!/usr/bin/env python3
"""Build a beginner-friendly software tutorial PPTX from step data.

Usage:
    python build_tutorial_ppt.py <steps.json> [--output <result.pptx>]

Layout: cover + agenda + one slide per step (before/after images side by side,
with explicit operation description) + optional scene result slides + completion slide.

Annotation mode (default: native editable PowerPoint shapes):
    Raw, unmodified screenshots are inserted. Yellow (before) and red (after)
    emphasis boxes are added as native PowerPoint shapes with no fill, so the
    learner can move, resize, recolor or delete any box directly in PowerPoint.
    Pass --raster-annotation to fall back to burned-in PNG copies instead.

Requires: python-pptx; Pillow for automatic before/after difference detection.
"""

import argparse
import json
import sys
import tempfile
from pathlib import Path

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.oxml.ns import qn
    from pptx.util import Inches, Pt
except ImportError:
    print("缺少依赖 python-pptx，请先执行: python -m pip install python-pptx Pillow")
    sys.exit(1)

try:
    import annotate_screenshots as ann
    HAS_ANN = True
except ImportError:
    HAS_ANN = False

FONT = "微软雅黑"
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
PRIMARY = RGBColor(0x1F, 0x4E, 0x79)
LIGHT = RGBColor(0xE8, 0xF1, 0xF8)
BEFORE = RGBColor(0xD9, 0x80, 0x26)
AFTER = RGBColor(0x2E, 0x8B, 0x57)
YELLOW = RGBColor(0xFF, 0xD6, 0x00)
RED = RGBColor(0xE6, 0x00, 0x12)
TEXT = RGBColor(0x22, 0x22, 0x22)
MUTED = RGBColor(0x66, 0x66, 0x66)
BORDER = RGBColor(0xD8, 0xE2, 0xEA)
RESULT_BG = RGBColor(0xF2, 0xF8, 0xF4)

SLIDE_W = 13.333
SLIDE_H = 7.5
MARGIN = 0.5
IMG_W = (SLIDE_W - 2 * MARGIN - 0.3) / 2
IMG_TOP = 1.55
IMG_H = 3.78


def set_font(run, size, bold=False, color=TEXT, name=FONT):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    rpr = run._r.get_or_add_rPr()
    ea = rpr.find(qn("a:ea"))
    if ea is None:
        ea = rpr.makeelement(qn("a:ea"), {})
        rpr.append(ea)
    ea.set("typeface", name)


def add_rect(slide, left, top, width, height, fill, line=None, rounded=False):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line
    return shape


def add_text(slide, left, top, width, height, text, size=16, bold=False,
             color=TEXT, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.01)
    tf.margin_bottom = Inches(0.01)
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = str(text)
    set_font(r, size, bold, color)
    return box


def add_rich_lines(slide, left, top, width, height, lines, line_spacing=1.15):
    """lines: list of list of (text, size, bold, color) tuples."""
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for i, runs in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(5)
        p.line_spacing = line_spacing
        for text, size, bold, color in runs:
            r = p.add_run()
            r.text = text
            set_font(r, size, bold, color)
    return box


def add_fit_picture(slide, path, left, top, width, height):
    """Insert picture proportionally centered inside the box; return its actual rect in inches."""
    pic = slide.shapes.add_picture(str(path), Inches(left), Inches(top), width=Inches(width))
    if pic.height > Inches(height):
        scale = Inches(height) / pic.height
        pic.width = int(pic.width * scale)
        pic.height = int(pic.height * scale)
    pic.left = int(Inches(left) + (Inches(width) - pic.width) / 2)
    pic.top = int(Inches(top) + (Inches(height) - pic.height) / 2)
    return (pic.left / 914400.0, pic.top / 914400.0,
            pic.width / 914400.0, pic.height / 914400.0)


def add_native_box(slide, pic_rect, box, color, line_pt, rounded=False,
                   label=None, shape_name="重点标注"):
    """Add an editable, fill-free native PowerPoint rectangle over a picture.

    `box` is normalized [x, y, w, h] relative to the full screenshot, which is
    mapped onto `pic_rect` (the actual displayed picture rect in inches).
    """
    px, py, pw, ph = pic_rect
    x, y, w, h = box
    left = px + x * pw
    top = py + y * ph
    width = max(0.06, w * pw)
    height = max(0.04, h * ph)
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, Inches(left), Inches(top),
                                   Inches(width), Inches(height))
    shape.name = shape_name
    shape.fill.background()
    shape.line.color.rgb = color
    shape.line.width = Pt(line_pt)
    if rounded:
        try:
            shape.adjustments[0] = 0.035
        except Exception:
            pass

    if label:
        chip_w = min(max(0.72, len(str(label)) * 0.20 + 0.28), 2.2)
        chip_h = 0.28
        cx = max(px + 0.04, min(left + 0.04, px + pw - chip_w - 0.04))
        cy = top - chip_h - 0.03
        if cy < py + 0.02:
            cy = min(top + 0.03, py + ph - chip_h - 0.02)
        chip = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                      Inches(cx), Inches(cy), Inches(chip_w), Inches(chip_h))
        chip.name = shape_name + "_标签"
        chip.fill.solid()
        chip.fill.fore_color.rgb = WHITE
        chip.line.color.rgb = color
        chip.line.width = Pt(1.0)
        add_text(slide, cx + 0.04, cy, chip_w - 0.08, chip_h, label,
                 size=10, bold=True, color=color, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
    return shape


def add_native_boxes(slide, pic_rect, boxes, color, line_pt, rounded,
                     label=None, name_prefix="重点标注", numbered=False):
    for i, box in enumerate(boxes or [], start=1):
        box_label = str(i) if (numbered and len(boxes) > 1) else (label if i == 1 else None)
        add_native_box(slide, pic_rect, box, color, line_pt, rounded=rounded,
                       label=box_label, shape_name=f"{name_prefix}_{i}")


def highlight_pair(step, before_path, after_path, tmpdir, idx, auto=True, width_ratio=0.006):
    """Return annotated copies for --raster-annotation mode (legacy fallback)."""
    if not HAS_ANN:
        return before_path, after_path
    out_before = Path(tmpdir) / f"step{idx:02d}_before_marked.png"
    out_after = Path(tmpdir) / f"step{idx:02d}_after_marked.png"
    ann.annotate_pair(step, before_path, after_path, out_before, out_after,
                      auto=auto, width_ratio=width_ratio)
    return out_before, out_after


def resolve_boxes_for_step(step, before_path, after_path, auto=True):
    if not HAS_ANN:
        return [], []
    return ann.resolve_boxes(step, before_path, after_path, auto=auto)


def resolve_path(base_dir: Path, value: str) -> Path:
    p = Path(value)
    return p if p.is_absolute() else base_dir / p


def blank_slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def add_cover(prs, data, step_count, result_count=0):
    slide = blank_slide(prs)
    add_rect(slide, 0, 0, SLIDE_W, 0.28, PRIMARY)
    add_text(slide, MARGIN, 1.55, SLIDE_W - 2 * MARGIN, 1.25,
             data.get("title", "软件操作教学"), size=34, bold=True, color=PRIMARY)
    add_text(slide, MARGIN, 2.85, SLIDE_W - 2 * MARGIN, 0.6,
             data.get("subtitle", "面向新手的逐步操作指南"), size=18, color=MUTED)
    software = data.get("software", "")
    if software:
        add_text(slide, MARGIN, 3.55, SLIDE_W - 2 * MARGIN, 0.45,
                 f"适用环境：{software}", size=15, color=MUTED)

    lines = [
        [("任务目标：", 16, True, PRIMARY), (data.get("goal", ""), 16, False, TEXT)],
        [("全程 ", 13, False, MUTED), (f"{step_count}", 13, True, PRIMARY),
         (" 步，每一步均配有操作前 / 操作后截图与操作说明。", 13, False, MUTED)],
    ]
    if result_count:
        lines.append([("含 ", 13, False, MUTED), (f"{result_count}", 13, True, AFTER),
                      (" 页场景任务结果展示，每个场景结尾均能看到真实产出。", 13, False, MUTED)])
    add_rect(slide, MARGIN, 4.35, SLIDE_W - 2 * MARGIN, 1.55, LIGHT, rounded=True)
    add_rich_lines(slide, MARGIN + 0.25, 4.52, SLIDE_W - 2 * MARGIN - 0.5, 1.25, lines)
    add_text(slide, MARGIN, 6.75, SLIDE_W - 2 * MARGIN, 0.4,
             "逐步操作教学课件", size=12, color=MUTED)


def add_agenda(prs, steps, results=None):
    slide = blank_slide(prs)
    add_rect(slide, 0, 0, SLIDE_W, 0.18, PRIMARY)
    add_text(slide, MARGIN, 0.45, SLIDE_W - 2 * MARGIN, 0.65,
             "操作目录", size=28, bold=True, color=PRIMARY)
    add_rect(slide, MARGIN, 1.18, SLIDE_W - 2 * MARGIN, 0.02, BORDER)

    n = len(steps)
    two_col = n > 12
    font_size = 13 if n > 20 else (14 if two_col else 16)
    if two_col:
        col_w = (SLIDE_W - 2 * MARGIN - 0.4) / 2
        per_col = (n + 1) // 2
        for i, step in enumerate(steps):
            col = 0 if i < per_col else 1
            row = i if i < per_col else i - per_col
            x = MARGIN + col * (col_w + 0.4)
            y = 1.42 + row * min(0.42, 5.6 / max(per_col, 1))
            add_text(slide, x, y, col_w, 0.38,
                     f"{step.get('id', i + 1):02d}   {step.get('title', '')}",
                     size=font_size, color=TEXT)
    else:
        row_h = min(0.42, 5.7 / max(n, 1))
        for i, step in enumerate(steps):
            y = 1.42 + i * row_h
            add_text(slide, MARGIN, y, SLIDE_W - 2 * MARGIN, 0.38,
                     f"{step.get('id', i + 1):02d}   {step.get('title', '')}",
                     size=font_size, color=TEXT)

    if results:
        names = " · ".join(r.get("scene", r.get("title", "场景结果")) for r in results)
        add_rect(slide, MARGIN, 6.45, SLIDE_W - 2 * MARGIN, 0.6, RESULT_BG, rounded=True)
        add_text(slide, MARGIN + 0.18, 6.45, SLIDE_W - 2 * MARGIN - 0.36, 0.6,
                 f"场景结果页：{names}", size=12, color=AFTER, anchor=MSO_ANCHOR.MIDDLE)


def add_step_slide(prs, step, idx, total, base_dir, tmpdir, auto_highlight=True,
                   highlight_width_ratio=0.006, native_annotation=True):
    slide = blank_slide(prs)
    add_rect(slide, 0, 0, SLIDE_W, 0.18, PRIMARY)

    add_rect(slide, MARGIN, 0.35, 0.68, 0.62, PRIMARY, rounded=True)
    add_text(slide, MARGIN, 0.35, 0.68, 0.62, f"{idx:02d}",
             size=20, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    title = step.get("title", "")
    title_size = 26 if len(title) <= 26 else (22 if len(title) <= 38 else 19)
    add_text(slide, MARGIN + 0.85, 0.36, SLIDE_W - 2 * MARGIN - 2.4, 0.62,
             title, size=title_size, bold=True, color=PRIMARY, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, SLIDE_W - MARGIN - 1.5, 0.48, 1.5, 0.4,
             f"第 {idx} / {total} 步", size=13, color=MUTED,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    add_rect(slide, MARGIN, 1.04, SLIDE_W - 2 * MARGIN, 0.02, BORDER)

    left_x = MARGIN
    right_x = MARGIN + IMG_W + 0.3

    add_rect(slide, left_x, 1.15, IMG_W, 0.34, BEFORE)
    add_text(slide, left_x + 0.12, 1.15, IMG_W - 0.24, 0.34, "操作前  BEFORE",
             size=14, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    add_rect(slide, right_x, 1.15, IMG_W, 0.34, AFTER)
    add_text(slide, right_x + 0.12, 1.15, IMG_W - 0.24, 0.34, "操作后  AFTER",
             size=14, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)

    before_path = resolve_path(base_dir, step["before"])
    after_path = resolve_path(base_dir, step["after"])

    b_boxes, a_boxes = resolve_boxes_for_step(step, before_path, after_path, auto=auto_highlight)
    if native_annotation:
        before_img, after_img = before_path, after_path
    else:
        before_img, after_img = highlight_pair(step, before_path, after_path, tmpdir, idx,
                                               auto=auto_highlight, width_ratio=highlight_width_ratio)

    add_rect(slide, left_x, IMG_TOP, IMG_W, IMG_H, WHITE, line=BORDER)
    add_rect(slide, right_x, IMG_TOP, IMG_W, IMG_H, WHITE, line=BORDER)
    left_rect = add_fit_picture(slide, before_img, left_x + 0.04, IMG_TOP + 0.04, IMG_W - 0.08, IMG_H - 0.08)
    right_rect = add_fit_picture(slide, after_img, right_x + 0.04, IMG_TOP + 0.04, IMG_W - 0.08, IMG_H - 0.08)

    if native_annotation:
        add_native_boxes(slide, left_rect, b_boxes, YELLOW, 3.2, rounded=False,
                         label=step.get("before_highlight_label"), name_prefix="操作位置_黄框",
                         numbered=(step.get("before_highlight_policy") == "all"))
        add_native_boxes(slide, right_rect, a_boxes, RED, 2.2, rounded=True,
                         label=step.get("highlight_label"), name_prefix="变化结果_红框")

    add_text(slide, left_x, 5.38, IMG_W, 0.35,
             step.get("before_note", "操作开始前的界面"), size=12, color=MUTED)
    add_text(slide, right_x, 5.38, IMG_W, 0.35,
             step.get("after_note", "操作完成后的界面"), size=12, color=MUTED)

    add_rect(slide, MARGIN, 5.78, SLIDE_W - 2 * MARGIN, 1.45, LIGHT, rounded=True)
    lines = [
        [("操作：", 17, True, PRIMARY), (step.get("action", ""), 17, False, TEXT)],
        [("完成后你应该看到：", 14, True, AFTER), (step.get("after_note", ""), 14, False, TEXT)],
    ]
    if step.get("tip"):
        lines.append([("小提示：", 13, True, BEFORE), (step["tip"], 13, False, MUTED)])
    add_rich_lines(slide, MARGIN + 0.2, 5.9, SLIDE_W - 2 * MARGIN - 0.4, 1.3, lines, line_spacing=1.05)


def add_result_slide(prs, result, base_dir, native_annotation=True, auto_highlight=True):
    """Dedicated slide showing the real outcome of one scenario."""
    slide = blank_slide(prs)
    add_rect(slide, 0, 0, SLIDE_W, 0.18, AFTER)
    scene = result.get("scene", "场景")
    title = result.get("title", "任务结果")
    badge_text = f"{scene} · 任务结果" if scene not in title else title
    add_text(slide, MARGIN, 0.38, SLIDE_W - 2 * MARGIN, 0.62,
             badge_text, size=26, bold=True, color=PRIMARY, anchor=MSO_ANCHOR.MIDDLE)
    add_rect(slide, MARGIN, 1.04, SLIDE_W - 2 * MARGIN, 0.02, BORDER)

    shot = result.get("screenshot")
    left_x = MARGIN
    pic_w = 7.15
    pic_top = 1.35
    pic_h = 4.85
    add_rect(slide, left_x, 1.15, pic_w, 0.34, AFTER)
    add_text(slide, left_x + 0.12, 1.15, pic_w - 0.24, 0.34, "真实执行结果  RESULT",
             size=14, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    add_rect(slide, left_x, pic_top, pic_w, pic_h, WHITE, line=BORDER)
    pic_rect = None
    if shot:
        shot_path = resolve_path(base_dir, shot)
        if shot_path.is_file():
            pic_rect = add_fit_picture(slide, shot_path, left_x + 0.04, pic_top + 0.04,
                                       pic_w - 0.08, pic_h - 0.08)
        else:
            add_text(slide, left_x + 0.2, pic_top + 0.2, pic_w - 0.4, 0.5,
                     f"结果截图缺失：{shot}", size=12, color=RED)

    if native_annotation and pic_rect:
        explicit = result.get("after_highlight")
        before_shot = result.get("before")
        if explicit not in (None, "auto") or (before_shot and auto_highlight):
            result_spec = dict(result)
            result_spec.setdefault("after_highlight", "auto")
            _, r_boxes = resolve_boxes_for_step(
                result_spec,
                resolve_path(base_dir, before_shot or shot or ""),
                resolve_path(base_dir, shot or ""),
                auto=bool(before_shot) and auto_highlight,
            )
            add_native_boxes(slide, pic_rect, r_boxes, RED, 2.2, rounded=True,
                             label=result.get("highlight_label"), name_prefix="场景结果_红框")

    right_x = left_x + pic_w + 0.3
    right_w = SLIDE_W - MARGIN - right_x

    add_rect(slide, right_x, 1.35, right_w, 0.34, PRIMARY)
    add_text(slide, right_x + 0.12, 1.35, right_w - 0.24, 0.34, "交付成果与核对要点",
             size=14, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    add_rect(slide, right_x, 1.69, right_w, 4.51, RESULT_BG, rounded=True)

    lines = []
    summary = result.get("summary", "")
    if summary:
        lines.append([("结果摘要：", 14, True, AFTER), (summary, 14, False, TEXT)])
    outputs = result.get("outputs") or []
    if outputs:
        lines.append([("交付物：", 14, True, PRIMARY)])
        for item in outputs:
            lines.append([("· " + str(item), 12, False, TEXT)])
    checks = result.get("checks") or []
    if checks:
        lines.append([("核对要点：", 14, True, PRIMARY)])
        for item in checks:
            lines.append([("· " + str(item), 12, False, TEXT)])
    tip = result.get("tip")
    if tip:
        lines.append([("小提示：", 12, True, BEFORE), (tip, 12, False, MUTED)])
    add_rich_lines(slide, right_x + 0.18, 1.84, right_w - 0.36, 4.2, lines, line_spacing=1.08)

    add_rect(slide, MARGIN, 6.38, SLIDE_W - 2 * MARGIN, 0.72, LIGHT, rounded=True)
    add_text(slide, MARGIN + 0.18, 6.38, SLIDE_W - 2 * MARGIN - 0.36, 0.72,
             result.get("footer", "以上为本次场景的真实执行结果，可在「最近」任务中继续追问或复用产出。"),
             size=13, color=MUTED, anchor=MSO_ANCHOR.MIDDLE)


def add_completion(prs, data, step_count, results=None):
    slide = blank_slide(prs)
    add_rect(slide, 0, 0, SLIDE_W, 0.28, PRIMARY)
    add_text(slide, MARGIN, 1.35, SLIDE_W - 2 * MARGIN, 0.9,
             "任务完成", size=36, bold=True, color=PRIMARY)
    add_text(slide, MARGIN, 2.25, SLIDE_W - 2 * MARGIN, 0.55,
             f"已完成全部 {step_count} 步操作，每一步均配有操作前 / 操作后截图与操作说明。",
             size=17, color=TEXT)

    box_h = 1.5 + (0.5 * len(results) if results else 0)
    add_rect(slide, MARGIN, 3.05, SLIDE_W - 2 * MARGIN, min(3.2, box_h), LIGHT, rounded=True)
    lines = [
        [("结束标志：", 16, True, PRIMARY), (data.get("goal", ""), 16, False, TEXT)],
    ]
    if results:
        lines.append([("各场景交付成果：", 15, True, AFTER)])
        for r in results:
            outs = "、".join(r.get("outputs") or []) or r.get("summary", "")
            lines.append([(f"· {r.get('scene', '场景')}：", 13, True, PRIMARY),
                          (outs, 13, False, TEXT)])
    else:
        lines.append([("请对照最后一步的「操作后」截图，确认结果与结束标志一致。", 13, False, MUTED)])
    add_rich_lines(slide, MARGIN + 0.25, 3.22, SLIDE_W - 2 * MARGIN - 0.5, 2.9, lines, line_spacing=1.08)
    add_text(slide, MARGIN, 6.75, SLIDE_W - 2 * MARGIN, 0.4,
             "软件操作教学课件 · 黄框与红框均为可编辑的 PowerPoint 形状", size=12, color=MUTED)


def main():
    if sys.platform == "win32" and hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser(description="Build software tutorial PPTX from step JSON")
    parser.add_argument("steps_json", help="Path to steps JSON file")
    parser.add_argument("--output", help="Output .pptx path (overrides the 'output' field)")
    parser.add_argument("--no-auto-highlight", action="store_true",
                        help="Disable automatic red-box detection; only draw explicit coordinates")
    parser.add_argument("--highlight-width-ratio", type=float, default=0.006,
                        help="Red box line width relative to the shorter image side (raster mode only)")
    parser.add_argument("--raster-annotation", action="store_true",
                        help="Burn boxes into temporary PNG copies instead of editable PowerPoint shapes")
    args = parser.parse_args()

    json_path = Path(args.steps_json).resolve()
    if not json_path.exists():
        print(f"错误：找不到步骤数据文件 {json_path}")
        sys.exit(1)

    data = json.loads(json_path.read_text(encoding="utf-8"))
    steps = data.get("steps", [])
    if not steps:
        print("错误：steps 为空，无法生成 PPT")
        sys.exit(1)

    for i, step in enumerate(steps, start=1):
        for key in ("before", "after"):
            img = resolve_path(json_path.parent, step.get(key, ""))
            if not img.is_file():
                print(f"错误：第 {i} 步的 {key} 截图不存在：{img}")
                print("请先运行 validate_steps.py 补齐截图并修复步骤数据。")
                sys.exit(1)

    results = data.get("results") or []
    for i, result in enumerate(results, start=1):
        shot = result.get("screenshot")
        if shot and not resolve_path(json_path.parent, shot).is_file():
            print(f"错误：场景结果 {i} 的截图不存在：{shot}")
            sys.exit(1)

    if args.output:
        out_path = Path(args.output).resolve()
    elif data.get("output"):
        out_path = resolve_path(json_path.parent, data["output"]).resolve()
    else:
        out_path = json_path.parent / "software_tutorial.pptx"
    out_path.parent.mkdir(parents=True, exist_ok=True)

    native_annotation = not args.raster_annotation
    if not native_annotation and not HAS_ANN:
        print("提醒：未安装 Pillow，已跳过黄/红重点框绘制。执行 python -m pip install Pillow 后可启用。")

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)

    result_by_step = {}
    trailing_results = []
    for r in results:
        after_step = r.get("after_step")
        if isinstance(after_step, int) and 1 <= after_step <= len(steps):
            result_by_step.setdefault(after_step, []).append(r)
        else:
            trailing_results.append(r)

    with tempfile.TemporaryDirectory(prefix="tutorial_ppt_") as tmpdir:
        add_cover(prs, data, len(steps), len(results))
        add_agenda(prs, steps, results)
        for idx, step in enumerate(steps, start=1):
            add_step_slide(prs, step, idx, len(steps), json_path.parent, tmpdir,
                           auto_highlight=not args.no_auto_highlight,
                           highlight_width_ratio=args.highlight_width_ratio,
                           native_annotation=native_annotation)
            for r in result_by_step.get(idx, []):
                add_result_slide(prs, r, json_path.parent,
                                 native_annotation=native_annotation,
                                 auto_highlight=not args.no_auto_highlight)
        for r in trailing_results:
            add_result_slide(prs, r, json_path.parent,
                             native_annotation=native_annotation,
                             auto_highlight=not args.no_auto_highlight)
        add_completion(prs, data, len(steps), results)

    prs.save(str(out_path))
    expected = 3 + len(steps) + len(results)
    print(f"生成成功：{out_path}")
    mode = "原生可编辑 PPT 形状" if native_annotation else "位图烧录副本"
    print(f"标注模式：{mode}")
    print(f"共 {len(prs.slides)} 页（封面 + 目录 + {len(steps)} 个步骤页 + {len(results)} 个场景结果页 + 完成页，应为 {expected} 页）")
    if len(prs.slides) != expected:
        print("警告：页数与预期不一致，请检查生成结果。")


if __name__ == "__main__":
    main()
