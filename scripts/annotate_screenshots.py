#!/usr/bin/env python3
"""Red-box annotation for tutorial screenshots.

Every step's emphasized area is marked with a bright red rounded rectangle
(like a hand-drawn review box), matching the example:

    ┌───────────────────────────┐
    │  强调区域 / 点击或变化位置  │
    └───────────────────────────┘

Two-color annotation:
  - "before" (操作前) screenshot: a thick YELLOW box marks the control / area
    where the operation will happen (the click / input target).
    Source: `before_highlight` ([x,y,w,h] or list of boxes), or
    `before_action_point` ([x,y] normalized click center, expanded by
    `before_box_size` default [0.17, 0.072]).
  - "after" (操作后) screenshot: a RED box marks the visible difference/result.
    Source: `after_highlight` ([x,y,w,h] or list), or automatic change
    detection when absent / null / "auto".

Set a field to "none" or [] to suppress boxes for that image.

Usage as standalone CLI:
    python annotate_screenshots.py --steps steps.json
    python annotate_screenshots.py --steps steps.json --out-dir marked --label "重点"
    python annotate_screenshots.py --pair before.png after.png --out-dir marked

Used automatically by build_tutorial_ppt.py (no need to pre-annotate files).
Requires: Pillow.
"""

import argparse
import json
import sys
from pathlib import Path

try:
    from PIL import Image, ImageChops, ImageDraw, ImageFont, ImageStat
except ImportError:
    Image = None
    print("缺少依赖 Pillow，请先执行: python -m pip install Pillow", file=sys.stderr)
    sys.exit(1)

RED = (230, 0, 18)
YELLOW = (255, 214, 0)
BEFORE_BOX_SIZE = (0.17, 0.072)
DEFAULT_MAX_SIDE = 960
DEFAULT_CELL = 12
DEFAULT_DIFF_THRESHOLD = 18
DEFAULT_CELL_RATIO = 0.08
DEFAULT_MAX_BOXES = 3


def _norm(box, W, H):
    x0, y0, x1, y1 = box
    return [max(0.0, x0 / W), max(0.0, y0 / H),
            max(0.0, (x1 - x0) / W), max(0.0, (y1 - y0) / H)]


def _pad(box, pad=0.008):
    x, y, w, h = box
    x0 = max(0.0, x - pad)
    y0 = max(0.0, y - pad)
    x1 = min(1.0, x + w + pad)
    y1 = min(1.0, y + h + pad)
    return [x0, y0, x1 - x0, y1 - y0]


def _components(grid, cols, rows, merge_gap=2):
    """Return merged bounding boxes of True cells as (c0, r0, c1, r1) exclusive."""
    seen = [[False] * cols for _ in range(rows)]
    comps = []
    for r in range(rows):
        for c in range(cols):
            if not grid[r][c] or seen[r][c]:
                continue
            stack = [(c, r)]
            seen[r][c] = True
            c0 = c1 = c
            r0 = r1 = r
            while stack:
                x, y = stack.pop()
                c0, c1 = min(c0, x), max(c1, x)
                r0, r1 = min(r0, y), max(r1, y)
                for dx in (-1, 0, 1):
                    for dy in (-1, 0, 1):
                        nx, ny = x + dx, y + dy
                        if 0 <= nx < cols and 0 <= ny < rows and grid[ny][nx] and not seen[ny][nx]:
                            seen[ny][nx] = True
                            stack.append((nx, ny))
            comps.append([c0, r0, c1 + 1, r1 + 1])

    # Merge nearby components so fragmented text/UI changes form one readable box.
    changed = True
    while changed and len(comps) > 1:
        changed = False
        merged = []
        comps.sort(key=lambda b: (b[0], b[1]))
        i = 0
        while i < len(comps):
            a = comps[i][:]
            j = i + 1
            while j < len(comps):
                b = comps[j]
                if (a[0] - merge_gap <= b[2] and b[0] - merge_gap <= a[2]
                        and a[1] - merge_gap <= b[3] and b[1] - merge_gap <= a[3]):
                    a = [min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3])]
                    j += 1
                    changed = True
                else:
                    break
            merged.append(a)
            i = j
        comps = merged
    return comps


def detect_change_boxes(before_path, after_path, max_side=DEFAULT_MAX_SIDE,
                        cell=DEFAULT_CELL, threshold=DEFAULT_DIFF_THRESHOLD,
                        cell_ratio=DEFAULT_CELL_RATIO, max_boxes=DEFAULT_MAX_BOXES):
    """Detect normalized [x, y, w, h] boxes covering visible before/after differences."""
    with Image.open(before_path) as b_src, Image.open(after_path) as a_src:
        b = b_src.convert("RGB")
        a = a_src.convert("RGB")
    if b.size != a.size:
        a = a.resize(b.size)
    W, H = b.size
    scale = min(1.0, max_side / max(W, H))
    sw, sh = max(1, int(W * scale)), max(1, int(H * scale))
    b_small = b.resize((sw, sh))
    a_small = a.resize((sw, sh))
    diff = ImageChops.difference(b_small, a_small).convert("L")
    changed = diff.point(lambda v: 255 if v > threshold else 0)

    # Prefer regions where NEW visible content appeared in the after screenshot.
    # This ignores side effects such as disappearing suggestion cards, blinking
    # spinners or status dots that often accompany a real action.
    a_gray = a_small.convert("L").point(lambda v: 255 if v < 225 else 0)
    r_ch, g_ch, b_ch = a_small.split()
    colorful = ImageChops.lighter(ImageChops.difference(r_ch, g_ch),
                                  ImageChops.difference(g_ch, b_ch))
    colorful = colorful.point(lambda v: 255 if v > 20 else 0)
    non_bg = ImageChops.lighter(a_gray, colorful)
    added = ImageChops.darker(changed, non_bg)

    cols = max(1, sw // cell)
    rows = max(1, sh // cell)
    cw, ch = sw / cols, sh / rows

    def build_grid(mask):
        grid = [[False] * cols for _ in range(rows)]
        count = 0
        for r in range(rows):
            y0, y1 = int(r * ch), min(sh, int((r + 1) * ch))
            for c in range(cols):
                x0, x1 = int(c * cw), min(sw, int((c + 1) * cw))
                tile = mask.crop((x0, y0, max(x0 + 1, x1), max(y0 + 1, y1)))
                if ImageStat.Stat(tile).mean[0] / 255.0 >= cell_ratio:
                    grid[r][c] = True
                    count += 1
        return grid, count

    grid, total_active = build_grid(added)
    if total_active < 2:
        grid, total_active = build_grid(changed)
    if total_active == 0:
        bb = changed.getbbox()
        return [_pad(_norm(bb, sw, sh), 0.015)] if bb else []

    comps = _components(grid, cols, rows, merge_gap=2)
    boxes = []
    for c0, r0, c1, r1 in comps:
        area = (c1 - c0) * (r1 - r0)
        if area < 3:
            continue
        box = _norm((c0 * cw, r0 * ch, c1 * cw, r1 * ch), sw, sh)
        # Discard tiny status dots / animated spinners and narrow vertical strips.
        if box[2] < 0.025 or box[3] < 0.018 or box[2] * box[3] < 0.0008:
            continue
        if box[2] / max(box[3], 1e-6) < 0.12 and box[2] * box[3] < 0.01:
            continue
        # Full-screen page switch: shrink slightly inward so the red frame stays visible.
        if box[2] > 0.94 and box[3] > 0.94:
            box = [box[0] + 0.02, box[1] + 0.02, box[2] - 0.04, box[3] - 0.04]
        boxes.append(_pad(box, 0.006))

    if not boxes:
        bb = changed.getbbox()
        return [_pad(_norm(bb, sw, sh), 0.015)] if bb else []

    boxes.sort(key=lambda b: b[2] * b[3], reverse=True)
    # Drop boxes fully contained inside a larger box.
    kept = []
    for b in boxes:
        if any(b[0] >= k[0] and b[1] >= k[1] and b[0] + b[2] <= k[0] + k[2]
               and b[1] + b[3] <= k[1] + k[3] for k in kept):
            continue
        kept.append(b)
    return kept[:max_boxes]


def normalize_boxes(value):
    """Accept None, 'auto', 'none', a single [x,y,w,h], or a list of boxes."""
    if value is None or value == "auto":
        return "auto"
    if value == "none" or value == "" or value == []:
        return []
    if isinstance(value, (list, tuple)) and len(value) == 4 and all(isinstance(v, (int, float)) for v in value):
        return [[float(v) for v in value]]
    if isinstance(value, (list, tuple)):
        out = []
        for item in value:
            if isinstance(item, (list, tuple)) and len(item) == 4:
                out.append([float(v) for v in item])
        return out
    return []


def _load_font(size):
    candidates = [
        "C:/Windows/Fonts/msyhbd.ttc",
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/simhei.ttf",
        "/System/Library/Fonts/PingFang.ttc",
    ]
    for p in candidates:
        if Path(p).exists():
            try:
                return ImageFont.truetype(p, size)
            except Exception:
                pass
    return ImageFont.load_default()


def draw_boxes(image_path, boxes, dest, label=None, color=RED, width_ratio=0.006,
               radius_ratio=0.014, numbered=False):
    """Draw bright emphasis rectangles (and optional label/number chips) on a copy."""
    with Image.open(image_path) as src:
        im = src.convert("RGB")
    if not boxes:
        im.save(dest)
        return dest
    W, H = im.size
    draw = ImageDraw.Draw(im)
    line = max(3, int(min(W, H) * width_ratio))
    radius = max(4, int(min(W, H) * radius_ratio))

    for spec in boxes:
        x, y, w, h = spec
        x0, y0 = int(x * W), int(y * H)
        x1, y1 = int((x + w) * W), int((y + h) * H)
        x0, y0 = max(line, x0), max(line, y0)
        x1, y1 = min(W - line, x1), min(H - line, y1)
        if x1 <= x0 + line or y1 <= y0 + line:
            continue
        draw.rounded_rectangle((x0, y0, x1, y1), radius=radius, outline=color, width=line)

    def chip(x, y, text):
        font_size = max(14, int(min(W, H) * 0.018))
        font = _load_font(font_size)
        tb = draw.textbbox((0, 0), text, font=font)
        tw, th = tb[2] - tb[0], tb[3] - tb[1]
        pad_x, pad_y = int(font_size * 0.45), int(font_size * 0.22)
        chip_w, chip_h = tw + 2 * pad_x, th + 2 * pad_y
        cx = max(line, min(W - chip_w - line, int(x * W) + int(line * 1.5)))
        cy = int(y * H) - chip_h - int(line * 0.6)
        if cy < line:
            cy = int(y * H) + int(line * 1.2)
        draw.rounded_rectangle((cx, cy, cx + chip_w, cy + chip_h),
                               radius=int(chip_h * 0.25), fill=(255, 255, 255),
                               outline=color, width=max(2, line // 2))
        draw.text((cx + pad_x - tb[0], cy + pad_y - tb[1]), text, font=font, fill=color)

    if numbered and len(boxes) > 1:
        for i, spec in enumerate(boxes, start=1):
            chip(spec[0], spec[1], str(i))
    elif label and boxes:
        chip(boxes[0][0], boxes[0][1], label)

    dest = Path(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    im.save(dest)
    return dest


def box_around_point(point, size=BEFORE_BOX_SIZE):
    """Expand a normalized click/action center [x, y] into a control-sized box."""
    x, y = float(point[0]), float(point[1])
    w, h = float(size[0]), float(size[1])
    x0 = max(0.0, min(1.0 - w, x - w / 2))
    y0 = max(0.0, min(1.0 - h, y - h / 2))
    return [x0, y0, w, h]


def _resolve_sizes(points, step):
    """Resolve one control-box size per action point."""
    raw = step.get("before_box_sizes") or step.get("before_box_size") or BEFORE_BOX_SIZE
    if (isinstance(raw, (list, tuple)) and len(raw) == 2
            and all(isinstance(v, (int, float)) for v in raw)):
        return [raw] * len(points)
    if isinstance(raw, (list, tuple)) and raw and all(
            isinstance(s, (list, tuple)) and len(s) == 2 for s in raw):
        return [raw[min(i, len(raw) - 1)] for i in range(len(points))]
    return [BEFORE_BOX_SIZE] * len(points)


def resolve_boxes(step, before_path, after_path, auto=True):
    """Return (before_boxes_yellow, after_boxes_red) for one step.

    Yellow-box priority and ordering rules (first-action anchor):
      1. Explicit `before_highlight` (single box or list of control boxes).
      2. `before_action_points` / `before_action_point` expanded by
         `before_box_sizes` / `before_box_size`. By default only the FIRST
         action point is boxed (`before_highlight_policy="first"`), because a
         step's yellow box marks the entry point of the operation (e.g. clicking
         "新建任务" in the sidebar before typing in the input box). Use
         `before_highlight_policy="all"` to number and box every action point.
    """
    raw_b = step.get("before_highlight")
    if raw_b is not None and raw_b != "auto":
        before_boxes = normalize_boxes(raw_b)
    else:
        points = step.get("before_action_points")
        if points is None and step.get("before_action_point") is not None:
            points = [step["before_action_point"]]
        points = [p for p in (points or []) if isinstance(p, (list, tuple)) and len(p) == 2]
        sizes = _resolve_sizes(points, step)
        if step.get("before_highlight_policy") == "all":
            before_boxes = [box_around_point(p, s) for p, s in zip(points, sizes)]
        else:
            before_boxes = [box_around_point(points[0], sizes[0])] if points else []

    a_spec = normalize_boxes(step.get("after_highlight"))
    auto_boxes = detect_change_boxes(before_path, after_path) if auto else []
    after_boxes = auto_boxes if a_spec == "auto" else a_spec
    return before_boxes, after_boxes


def annotate_pair(step, before_path, after_path, out_before, out_after,
                  auto=True, label=None, width_ratio=0.006,
                  before_width_ratio=0.012, before_radius_ratio=0.004):
    """Create annotated copies: yellow operation box on before, red result box on after."""
    b_boxes, a_boxes = resolve_boxes(step, before_path, after_path, auto=auto)
    b_label = label or step.get("before_highlight_label")
    a_label = label or step.get("highlight_label")
    draw_boxes(before_path, b_boxes, out_before, label=b_label if b_boxes else None,
               color=YELLOW, width_ratio=before_width_ratio, radius_ratio=before_radius_ratio,
               numbered=(step.get("before_highlight_policy") == "all"))
    draw_boxes(after_path, a_boxes, out_after, label=a_label if a_boxes else None,
               color=RED, width_ratio=width_ratio)
    return b_boxes, a_boxes


def main():
    if sys.platform == "win32" and hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="Draw red emphasis boxes on tutorial screenshots")
    ap.add_argument("--steps", help="Path to steps.json")
    ap.add_argument("--pair", nargs=2, metavar=("BEFORE", "AFTER"), help="Single before/after pair")
    ap.add_argument("--out-dir", help="Output directory (default: <steps dir>/screenshots_annotated)")
    ap.add_argument("--label", help="Optional label chip, e.g. '重点'")
    ap.add_argument("--action-point", nargs=2, type=float, metavar=("X", "Y"),
                    help="Normalized [x,y] operation center for yellow before box (pair mode)")
    ap.add_argument("--no-auto", action="store_true", help="Disable auto change detection")
    ap.add_argument("--width-ratio", type=float, default=0.006, help="Line width / min image side")
    args = ap.parse_args()

    if not args.steps and not args.pair:
        ap.error("provide --steps or --pair")
    auto = not args.no_auto

    if args.pair:
        base = Path(args.pair[0]).parent
        out_dir = Path(args.out_dir) if args.out_dir else base / "screenshots_annotated"
        out_dir.mkdir(parents=True, exist_ok=True)
        step = {"after_highlight": "auto"}
        if args.action_point:
            step["before_action_point"] = args.action_point
        b, a = annotate_pair(step, args.pair[0], args.pair[1],
                             out_dir / ("before_" + Path(args.pair[0]).name),
                             out_dir / ("after_" + Path(args.pair[1]).name),
                             auto=auto, label=args.label, width_ratio=args.width_ratio)
        print(json.dumps({"before_boxes": b, "after_boxes": a, "out_dir": str(out_dir)},
                         ensure_ascii=False, indent=2))
        return

    json_path = Path(args.steps).resolve()
    data = json.loads(json_path.read_text(encoding="utf-8"))
    out_dir = Path(args.out_dir) if args.out_dir else json_path.parent / "screenshots_annotated"
    out_dir.mkdir(parents=True, exist_ok=True)
    total_boxes = 0
    for i, step in enumerate(data.get("steps", []), start=1):
        bpath = step["before"] if Path(step["before"]).is_absolute() else json_path.parent / step["before"]
        apath = step["after"] if Path(step["after"]).is_absolute() else json_path.parent / step["after"]
        b, a = annotate_pair(step, bpath, apath,
                             out_dir / f"step{i:02d}_before.png",
                             out_dir / f"step{i:02d}_after.png",
                             auto=auto, label=args.label, width_ratio=args.width_ratio)
        total_boxes += len(b) + len(a)
        print(f"step {i:02d}: before={len(b)} boxes, after={len(a)} boxes")
    print(f"完成：{len(data.get('steps', []))} 步，共 {total_boxes} 个黄/红框，输出目录 {out_dir}")


if __name__ == "__main__":
    main()
