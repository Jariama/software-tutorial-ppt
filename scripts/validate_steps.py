#!/usr/bin/env python3
"""Validate step data for software-tutorial-ppt.

Usage:
    python validate_steps.py <steps.json>

Checks required fields, consecutive step ids, explicit operation descriptions,
and that every step has a pair of distinct, existing before/after screenshots.
Uses only the Python standard library.
"""

import json
import re
import sys
from pathlib import Path

IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp", ".tif", ".tiff"}
# Uppercase template tokens like {PPT_SUMMARY} that must be filled before generating.
PLACEHOLDER_RE = re.compile(r"\{[A-Z][A-Z0-9_]{2,}\}")


def collect_placeholders(node, path, found):
    """Collect unresolved template tokens from every string in the data tree."""
    if isinstance(node, str):
        for token in PLACEHOLDER_RE.findall(node):
            found.setdefault(token, []).append(path)
    elif isinstance(node, list):
        for i, item in enumerate(node):
            collect_placeholders(item, f"{path}[{i}]", found)
    elif isinstance(node, dict):
        for key, value in node.items():
            collect_placeholders(value, f"{path}.{key}" if path else key, found)


def resolve_image(base_dir: Path, value: str) -> Path:
    p = Path(value)
    if not p.is_absolute():
        p = base_dir / p
    return p.resolve()


def check_highlight(value, label: str, errors: list):
    """Accept 'auto' / 'none' / [] / [x,y,w,h] / [[x,y,w,h], ...]."""
    if value in ("auto", "none"):
        return
    if not isinstance(value, (list, tuple)):
        errors.append(f"{label} 必须是 'auto'、'none'、[x,y,w,h] 或其数组")
        return
    if len(value) == 0:
        return
    boxes = [value] if (len(value) == 4 and all(isinstance(v, (int, float)) for v in value)) else value
    if not isinstance(boxes, (list, tuple)):
        errors.append(f"{label} 格式不正确，应为 [x,y,w,h] 或其数组")
        return
    for bi, nums in enumerate(boxes):
        tag = label if len(boxes) == 1 else f"{label}[{bi}]"
        if not isinstance(nums, (list, tuple)) or len(nums) != 4:
            errors.append(f"{tag} 必须是 4 个数字组成的数组 [x, y, w, h]")
            continue
        if not all(isinstance(v, (int, float)) for v in nums):
            errors.append(f"{tag} 必须为数字")
            continue
        x, y, w, h = nums
        if not (0 <= x <= 1 and 0 <= y <= 1 and 0 < w <= 1 and 0 < h <= 1):
            errors.append(f"{tag} 取值应满足 0<=x,y<=1 且 0<w,h<=1")
        elif x + w > 1.0001 or y + h > 1.0001:
            errors.append(f"{tag} 超出图片边界（x+w 或 y+h 大于 1）")


def validate(json_path: Path):
    errors = []
    warnings = []

    if not json_path.exists():
        return False, [f"步骤数据文件不存在：{json_path}"], [], 0, 0

    try:
        data = json.loads(json_path.read_text(encoding="utf-8"))
    except Exception as exc:
        return False, [f"JSON 解析失败：{exc}"], [], 0, 0

    if not isinstance(data, dict):
        return False, ["顶层必须是 JSON 对象"], [], 0, 0

    # Guard against literal placeholders leaking into slides: result summaries,
    # outputs and checks are templates too and need the same .format() pass as
    # step text (e.g. {PPT_SUMMARY}, {EXCEL_OUT1}).
    found = {}
    collect_placeholders(data, "", found)
    for token, paths in sorted(found.items()):
        errors.append(
            f"存在未替换的模板占位符 {token}（{len(paths)} 处，例如 {paths[0]}）；"
            "步骤文案与场景结果页文案都要先用场景配置 .format(**values) 填充再生成 PPT"
        )

    for key in ("title", "goal", "steps"):
        val = data.get(key)
        if val is None or (isinstance(val, str) and not val.strip()):
            errors.append(f"缺少顶层必填字段：{key}")

    steps = data.get("steps")
    if not isinstance(steps, list) or len(steps) == 0:
        errors.append("steps 必须是非空数组")
        return False, errors, warnings, 0, 0

    base_dir = json_path.parent
    image_count = 0

    for idx, step in enumerate(steps, start=1):
        prefix = f"步骤 {idx}"
        if not isinstance(step, dict):
            errors.append(f"{prefix} 必须是对象")
            continue

        sid = step.get("id")
        if sid != idx:
            errors.append(f"{prefix} 的 id 必须为 {idx}（当前为 {sid!r}），编号需从 1 连续递增")

        for key in ("title", "action", "after_note"):
            val = step.get(key)
            if not isinstance(val, str) or not val.strip():
                errors.append(f"{prefix} 缺少非空的 {key}")

        before = step.get("before")
        after = step.get("after")
        for key, value in (("before", before), ("after", after)):
            if not isinstance(value, str) or not value.strip():
                errors.append(f"{prefix} 缺少 {key} 截图路径")
                continue
            img = resolve_image(base_dir, value)
            if not img.exists():
                errors.append(f"{prefix} 的 {key} 截图不存在：{img}")
            elif not img.is_file():
                errors.append(f"{prefix} 的 {key} 路径不是文件：{img}")
            elif img.suffix.lower() not in IMAGE_EXTS:
                warnings.append(f"{prefix} 的 {key} 文件扩展名不是常见图片格式：{img.name}")
            else:
                image_count += 1

        if isinstance(before, str) and isinstance(after, str) and before.strip() and after.strip():
            if resolve_image(base_dir, before) == resolve_image(base_dir, after):
                errors.append(f"{prefix} 的 before 与 after 指向同一张图片，必须为操作前后两张不同的截图")

        for key in ("before_highlight", "after_highlight"):
            if step.get(key) is not None:
                check_highlight(step[key], f"{prefix} 的 {key}", errors)
        point = step.get("before_action_point")
        if point is not None and (not isinstance(point, (list, tuple)) or len(point) != 2
                                  or not all(isinstance(v, (int, float)) and 0 <= v <= 1 for v in point)):
            errors.append(f"{prefix} 的 before_action_point 必须是 0～1 的 [x, y] 坐标")
        points = step.get("before_action_points")
        if points is not None:
            if not isinstance(points, (list, tuple)) or len(points) == 0:
                errors.append(f"{prefix} 的 before_action_points 必须是非空的 [x, y] 坐标数组")
            else:
                for pi, p in enumerate(points):
                    if (not isinstance(p, (list, tuple)) or len(p) != 2
                            or not all(isinstance(v, (int, float)) and 0 <= v <= 1 for v in p)):
                        errors.append(f"{prefix} 的 before_action_points[{pi}] 必须是 0～1 的 [x, y] 坐标")
        policy = step.get("before_highlight_policy")
        if policy is not None and policy not in ("first", "all"):
            errors.append(f"{prefix} 的 before_highlight_policy 只能取 'first' 或 'all'")

    results = data.get("results") or []
    result_count = 0
    if not isinstance(results, list):
        errors.append("results 必须是数组")
    else:
        for ri, result in enumerate(results, start=1):
            prefix = f"场景结果 {ri}"
            if not isinstance(result, dict):
                errors.append(f"{prefix} 必须是对象")
                continue
            if not (result.get("scene") or result.get("title")):
                errors.append(f"{prefix} 缺少 scene 或 title")
            shot = result.get("screenshot")
            if not isinstance(shot, str) or not shot.strip():
                errors.append(f"{prefix} 缺少 screenshot 结果截图路径")
            else:
                img = resolve_image(base_dir, shot)
                if not img.is_file():
                    errors.append(f"{prefix} 的结果截图不存在：{img}")
                else:
                    result_count += 1
                    image_count += 1
            after_step = result.get("after_step")
            if after_step is not None and (not isinstance(after_step, int)
                                           or not (1 <= after_step <= len(steps))):
                errors.append(f"{prefix} 的 after_step 必须是 1～{len(steps)} 的整数")
            if result.get("after_highlight") is not None:
                check_highlight(result["after_highlight"], f"{prefix} 的 after_highlight", errors)

    last = steps[-1]
    if isinstance(last, dict):
        last_text = " ".join(str(last.get(k, "")) for k in ("title", "action", "after_note"))
        if not any(word in last_text for word in ("保存", "完成", "确认", "导出", "结束", "关闭", "验证")):
            warnings.append("最后一步未体现保存/确认/结果验证，请确认是否已覆盖到「本次任务结束」")

    return len(errors) == 0, errors, warnings, len(steps), image_count, result_count


def main():
    if sys.platform == "win32" and hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    if len(sys.argv) != 2:
        print("用法: python validate_steps.py <steps.json>")
        sys.exit(2)

    json_path = Path(sys.argv[1]).resolve()
    result = validate(json_path)
    ok, errors, warnings = result[0], result[1], result[2]

    print("=" * 60)
    print(f"校验文件: {json_path}")
    print("=" * 60)
    if len(result) >= 5:
        extra = f"    场景结果页: {result[5]}" if len(result) >= 6 else ""
        print(f"步骤数: {result[3]}    有效截图数: {result[4]}{extra}")

    for w in warnings:
        print(f"[提醒] {w}")
    if errors:
        print("-" * 60)
        for e in errors:
            print(f"[错误] {e}")
        print("-" * 60)
        print(f"校验未通过，共 {len(errors)} 项错误，请修复后重新校验。")
        sys.exit(1)

    print("全部检查通过：每一步均有操作说明与成对的操作前/操作后截图。")
    sys.exit(0)


if __name__ == "__main__":
    main()
