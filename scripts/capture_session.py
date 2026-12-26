#!/usr/bin/env python3
"""Config-driven live capture orchestrator for software-tutorial-ppt.

One target config describes the software/web app, its coordinates or DOM
locators, the step script, completion signal and demo data. The orchestrator
runs the fixed live-capture timing (before -> one action -> after -> verify),
fills every template placeholder, writes steps.json (+ results[]) and can
validate/build the PPTX in one pass.

Usage:
    python scripts/capture_session.py --target <target.json> [--out-dir DIR]
                                      [--start-step N] [--max-step M]
                                      [--build] [--dry-run]

Modes:
    desktop  -> scripts/win32_capture.py (Win32 pixel coordinates)
    browser  -> scripts/browser_capture.py serve (Playwright DOM locators)

--dry-run writes steps.json only (no window is touched), which is useful for
checking a new target config before doing the real capture.
"""

import argparse
import json
import subprocess
import sys
import time
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parent
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

try:
    from PIL import Image, ImageChops, ImageStat
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

DEFAULT_BEFORE_BOX = [0.17, 0.072]
DEFAULT_RESULT_AREA = [0.30, 0.27, 0.56, 0.42]


def emit(payload):
    print(json.dumps(payload, ensure_ascii=False), flush=True)


def fmt(value, values):
    """Fill template placeholders everywhere, including result-page text."""
    if isinstance(value, str):
        return value.format(**values)
    if isinstance(value, list):
        return [fmt(v, values) for v in value]
    if isinstance(value, dict):
        return {k: fmt(v, values) for k, v in value.items()}
    return value


class DesktopBackend:
    mode = "desktop"

    def __init__(self, target):
        import win32_capture as wc
        self.wc = wc
        self.window = target.get("window")
        self.screen = target.get("screen") or [2880, 1800]
        self.coords = target.get("coords", {})
        self.anchors = target.get("anchors", {})
        self.before_box = target.get("before_box_size", DEFAULT_BEFORE_BOX)
        win, _ = self.wc.find_window(self.window or "")
        if self.window and win is None:
            raise RuntimeError(f"未找到窗口：{self.window}")
        if win:
            self.wc.focus_window(win["hwnd"])

    def start(self):
        return {"ok": True, "action": "start", "window": self.window}

    def send(self, cmd):
        name = cmd["cmd"]
        if name == "capture":
            return self.wc.take_capture(cmd["out"], self.window, cmd.get("delay", 0.2))
        if name == "click":
            at = cmd["at"]
            pt = self.coords.get(at) if isinstance(at, str) else at
            if pt is None:
                return {"ok": False, "error": f"坐标未定义：{at}"}
            out = self.wc.click(int(pt[0]), int(pt[1]), double=cmd.get("double", False))
            time.sleep(float(cmd.get("wait", 0.4)))
            return out
        if name == "type":
            out = self.wc.type_text(cmd["text"])
            time.sleep(float(cmd.get("wait", 0.3)))
            return out
        if name == "hotkey":
            return self.wc.hotkey(cmd["keys"])
        if name == "wait":
            time.sleep(float(cmd.get("seconds", 1.0)))
            return {"ok": True, "action": "wait"}
        if name == "wait_result":
            return self.wait_result(cmd.get("completion"))
        if name == "box":
            return {"ok": True, "action": "box", "normalized": self.box(cmd["at"])}
        if name == "focus":
            win, _ = self.wc.find_window(self.window or "")
            return {"ok": bool(win and self.wc.focus_window(win["hwnd"]))}
        return {"ok": False, "error": f"未知命令：{name}"}

    def box(self, at):
        if isinstance(at, (list, tuple)) and len(at) == 4 and all(
                isinstance(v, (int, float)) and v <= 1 for v in at):
            return list(at)
        anchor = self.anchors.get(at) if isinstance(at, str) else None
        if anchor:
            return list(anchor)
        pt = self.coords.get(at) if isinstance(at, str) else at
        if pt is None:
            return None
        w, h = float(self.screen[0]), float(self.screen[1])
        bw, bh = self.before_box
        return [round(pt[0] / w - bw / 2, 4), round(pt[1] / h - bh / 2, 4), bw, bh]

    def center(self, at):
        pt = self.coords.get(at) if isinstance(at, str) else at
        return [round(pt[0] / float(self.screen[0]), 4),
                round(pt[1] / float(self.screen[1]), 4)] if pt else None

    def wait_result(self, completion):
        c = completion or {"type": "fixed", "wait": 2.0}
        kind = c.get("type", "fixed")
        if kind == "fixed":
            time.sleep(float(c.get("wait", 2.0)))
            return {"ok": True, "action": "wait_result"}
        min_wait = float(c.get("min_wait", 25.0))
        max_wait = float(c.get("max_wait", 540.0))
        poll = float(c.get("poll", 3.0))
        stable = int(c.get("stable_checks", 3))
        probe = Path(c.get("probe", "_session_probe.png"))
        t0 = time.time()
        streak = 0
        while time.time() - t0 < max_wait:
            elapsed = time.time() - t0
            if elapsed >= min_wait:
                self.wc.take_capture(probe, self.window, 0.1)
                if HAS_PIL:
                    # Same sliding-window test as the proven WorkBuddy capture:
                    # a black "stop generating" round button inside the band.
                    with Image.open(probe) as raw:
                        small = raw.convert("RGB").crop(tuple(c["box"])).resize((288, 70))
                    px = small.load()
                    dark_mode = c.get("dark", True)
                    best = 0
                    for yy in range(0, 70 - 12, 4):
                        for xx in range(0, 288 - 12, 4):
                            if dark_mode:
                                n = sum(1 for dy in range(12) for dx in range(12)
                                        if max(px[xx + dx, yy + dy]) < 90)
                            else:
                                n = sum(1 for dy in range(12) for dx in range(12)
                                        if (lambda r, g, b: g > 100 and g - r > 30 and g - b > 20)(
                                            *px[xx + dx, yy + dy]))
                            best = max(best, n)
                    reached = best <= int(c.get("threshold", 60))
                else:
                    reached = False
                try:
                    probe.unlink()
                except OSError:
                    pass
                if reached:
                    streak += 1
                    if streak >= stable:
                        return {"ok": True, "action": "wait_result",
                                "waited": round(elapsed, 1), "checks": streak}
                else:
                    streak = 0
            time.sleep(poll)
        return {"ok": False, "action": "wait_result",
                "error": f"完成判据超时（{max_wait}s），结果页不可当作已完成"}

    def close(self):
        return {"ok": True}


class BrowserBackend:
    mode = "browser"

    def __init__(self, target_path, target):
        self.target_path = str(Path(target_path).resolve())
        self.screen = target.get("screen") or target.get("browser", {}).get("viewport") or [1440, 900]
        self.proc = subprocess.Popen(
            [sys.executable, str(SCRIPTS / "browser_capture.py"), "serve",
             "--target", self.target_path],
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            text=True, encoding="utf-8", bufsize=1,
        )
        hello = self._read()
        if not hello or not hello.get("ok"):
            detail = hello.get("error") if hello else "无响应"
            self.close()
            raise RuntimeError(f"浏览器会话启动失败：{detail}")
        self.hello = hello

    def start(self):
        return self.hello

    def _read(self):
        line = self.proc.stdout.readline()
        if not line:
            err = self.proc.stderr.read() if self.proc.stderr else ""
            raise RuntimeError(f"浏览器会话已结束：{err[-500:]}")
        return json.loads(line)

    def send(self, cmd):
        self.proc.stdin.write(json.dumps(cmd, ensure_ascii=False) + "\n")
        self.proc.stdin.flush()
        out = self._read()
        if not out.get("ok", False) and cmd.get("cmd") != "quit":
            raise RuntimeError(f"浏览器命令 {cmd.get('cmd')} 失败：{out.get('error', out)}")
        return out

    def box(self, at):
        if isinstance(at, (list, tuple)) and len(at) == 4 and all(
                isinstance(v, (int, float)) and v <= 1 for v in at):
            return list(at)
        out = self.send({"cmd": "box", "at": at})
        if not out.get("ok") or not out.get("normalized"):
            return None
        b = out["normalized"]
        pad = float(0.004)
        return [max(0, round(b[0] - pad, 4)), max(0, round(b[1] - pad, 4)),
                min(1, round(b[2] + 2 * pad, 4)), min(1, round(b[3] + 2 * pad, 4))]

    def center(self, at):
        b = self.box(at)
        return [round(b[0] + b[2] / 2, 4), round(b[1] + b[3] / 2, 4)] if b else None

    def close(self):
        try:
            if self.proc and self.proc.poll() is None:
                self.send({"cmd": "quit"})
        except Exception:
            pass
        try:
            if self.proc and self.proc.poll() is None:
                self.proc.terminate()
        except Exception:
            pass
        return {"ok": True}


def diff_mean(p1, p2):
    if not HAS_PIL:
        return 1.0
    with Image.open(p1) as a0, Image.open(p2) as b0:
        a = a0.convert("RGB").resize((360, 225))
        b = b0.convert("RGB").resize((360, 225))
    return sum(ImageStat.Stat(ImageChops.difference(a, b)).mean) / 3


def build_values(target, out_dir):
    """Placeholder map shared by step text, action text and result text."""
    demo = target.get("demo_data")
    demo_dir = str((out_dir / (demo.get("out", "demo_data") if demo else "demo_data")).resolve())
    base = {
        "DEMO_DIR": demo_dir,
        "SOFTWARE": str(target.get("software", "")),
        "VERSION": str(target.get("version", "")),
        "OS": str(target.get("os", "")),
        "GOAL": str(target.get("goal", "")),
    }
    custom = {}
    for key, value in (target.get("values") or {}).items():
        text = str(value)
        try:
            text = text.format(**base)
        except (KeyError, IndexError, ValueError):
            pass
        custom[str(key).upper()] = text
    return {**base, **custom}


def first_click(step):
    for op in step.get("ops", []):
        if op.get("do") == "click":
            return op
    return None


def plan_step(tpl, idx, values, target):
    """Turn one config step into a steps.json step (no screenshots yet)."""
    step = {
        "id": idx,
        "title": fmt(tpl["title"], values),
        "action": fmt(tpl["action"], values),
        "before": f"screenshots/step{idx:02d}_before.png",
        "after": f"screenshots/step{idx:02d}_after.png",
        "before_note": fmt(tpl.get("before_note", ""), values),
        "after_note": fmt(tpl.get("after_note", ""), values),
        "before_highlight_policy": tpl.get("before_highlight_policy", "first"),
    }
    for key in ("scene", "tip", "highlight_label", "before_highlight_label"):
        if key in tpl:
            step[key] = fmt(tpl[key], values)
    highlight = tpl.get("before_highlight")
    if isinstance(highlight, str) and highlight in target.get("anchors", {}):
        highlight = target["anchors"][highlight]
    if highlight is not None and highlight != "auto":
        step["before_highlight"] = fmt(highlight, values)
    else:
        step["before_highlight"] = "auto"
    after = tpl.get("after_highlight")
    if after is not None:
        step["after_highlight"] = fmt(after, values)
    return step, [fmt(op, values) for op in tpl.get("ops", [])], tpl


def build_results(plan, values):
    results = []
    for step, _ops, tpl in plan:
        spec = tpl.get("result")
        if not spec:
            continue
        results.append({
            "scene": step.get("scene", ""),
            "title": step["title"],
            "after_step": step["id"],
            "before": step["before"],
            "screenshot": step["after"],
            "summary": fmt(spec.get("summary", ""), values),
            "outputs": fmt(spec.get("outputs", []), values),
            "checks": fmt(spec.get("checks", []), values),
            "tip": step.get("tip", ""),
        })
        for key in ("after_highlight", "highlight_label", "footer"):
            if key in spec:
                results[-1][key] = fmt(spec[key], values)
    return results


def run_ops(backend, ops, completion, step):
    for op in ops:
        do = op["do"]
        if do == "click":
            cmd = {"cmd": "click", "at": op["at"], "wait": op.get("wait", 0.4),
                   "double": op.get("double", False)}
            if op.get("modifiers"):
                cmd["modifiers"] = op["modifiers"]
        elif do == "type":
            cmd = {"cmd": "type", "text": op["text"], "wait": op.get("wait", 0.3)}
            if op.get("at"):
                cmd["at"] = op["at"]
            if op.get("clear"):
                cmd["clear"] = True
        elif do == "clear":
            cmd = {"cmd": "hotkey", "keys": "ControlOrMeta+A"}
            backend.send(cmd)
            cmd = {"cmd": "hotkey", "keys": "Backspace"}
            backend.send(cmd)
            time.sleep(float(op.get("wait", 0.3)))
            continue
        elif do == "hotkey":
            cmd = {"cmd": "hotkey", "keys": op["keys"]}
        elif do == "wait":
            cmd = {"cmd": "wait", "seconds": op.get("seconds", 1.0)}
        elif do == "wait_result":
            cmd = {"cmd": "wait_result"}
            if isinstance(backend, DesktopBackend):
                cmd["completion"] = completion
        elif do == "goto":
            if isinstance(backend, DesktopBackend):
                continue
            cmd = {"cmd": "goto", "url": op["url"], "wait": op.get("wait", 0.8)}
        elif do == "focus":
            cmd = {"cmd": "focus"}
        else:
            raise ValueError(f"未知动作：{do}")
        out = backend.send(cmd)
        if not out.get("ok", False):
            raise RuntimeError(f"动作失败 {do}: {out.get('error', out)}")
        if do == "click" and op.get("sync_highlight", False):
            box = backend.box(op["at"])
            if box:
                step["before_highlight"] = box


def anchor_highlight(backend, step, ops, tpl):
    """First-action anchoring: yellow box belongs to the first real click.

    Browser mode gets the DOM bounding box, so the yellow frame tracks the
    real control instead of a hand-measured pixel rectangle.
    """
    explicit = step.get("before_highlight") not in (None, "auto")
    click = first_click(tpl)
    at = click["at"] if click else tpl.get("before_highlight_at")
    if at is None:
        for op in ops:
            if op.get("do") in ("type", "clear") and op.get("at"):
                at = op["at"]
                break
    points = []
    for op in ops:
        targeted = op.get("do") == "click" or (op.get("do") in ("type", "clear") and op.get("at"))
        if targeted:
            c = backend.center(op["at"])
            if c:
                points.append(c)
    center = points[0] if points else None
    if not explicit:
        box = backend.box(at) if at is not None else None
        if box:
            step["before_highlight"] = box
            center = [round(box[0] + box[2] / 2, 4), round(box[1] + box[3] / 2, 4)]
        else:
            step.pop("before_highlight", None)
    if center is None:
        center = [round(DEFAULT_RESULT_AREA[0] + DEFAULT_RESULT_AREA[2] / 2, 4),
                  round(DEFAULT_RESULT_AREA[1] + DEFAULT_RESULT_AREA[3] / 2, 4)]
    step["before_action_points"] = points or [center]


def main():
    if sys.platform == "win32" and hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser()
    parser.add_argument("--target", required=True)
    parser.add_argument("--out-dir", default=None)
    parser.add_argument("--start-step", type=int, default=1)
    parser.add_argument("--max-step", type=int, default=None)
    parser.add_argument("--build", action="store_true")
    parser.add_argument("--dry-run", action="store_true")
    args = parser.parse_args()

    target_path = Path(args.target).resolve()
    target = json.loads(target_path.read_text(encoding="utf-8"))
    out_dir = Path(args.out_dir).resolve() if args.out_dir else target_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    shots = out_dir / "screenshots"
    shots.mkdir(parents=True, exist_ok=True)

    values = build_values(target, out_dir)
    demo = target.get("demo_data")
    if demo and not args.dry_run:
        cmd = [sys.executable, str(SCRIPTS / "generate_demo_data.py"),
               "--domain", demo.get("domain", "generic"),
               "--scenario", demo.get("scenario", "all"),
               "--out", str(out_dir / demo.get("out", "demo_data"))]
        if demo.get("seed") is not None:
            cmd += ["--seed", str(demo["seed"])]
        subprocess.run(cmd, check=True)

    templates = target["steps"]
    total = len(templates)
    end = args.max_step or total
    plan = [plan_step(t, i, values, target) for i, t in enumerate(templates, start=1)]
    selected = plan[args.start_step - 1:end]

    backend = None
    if not args.dry_run:
        mode = target.get("mode", "desktop")
        backend = (BrowserBackend(target_path, target) if mode == "browser"
                   else DesktopBackend(target))
        emit(backend.start())

    try:
        for step, ops, tpl in selected:
            i = step["id"]
            before = shots / f"step{i:02d}_before.png"
            after = shots / f"step{i:02d}_after.png"
            if not args.dry_run:
                out = backend.send({"cmd": "capture", "out": str(before)})
                if not out.get("ok"):
                    raise RuntimeError(f"before 截图失败：{out}")
                anchor_highlight(backend, step, ops, tpl)
                run_ops(backend, ops, target.get("completion"), step)
                out = backend.send({"cmd": "capture", "out": str(after)})
                if not out.get("ok"):
                    raise RuntimeError(f"after 截图失败：{out}")
                d = diff_mean(before, after)
                emit({"ok": True, "step": i, "total": total, "title": step["title"],
                      "diff": round(d, 2), "flag": "OK" if d > 1.0 else "LOW_DIFF"})
            else:
                if "before_highlight" not in step:
                    step["before_highlight"] = target.get("anchors", {}).get("default") or DEFAULT_RESULT_AREA
                step.setdefault("before_action_points", [[0.5, 0.5]])
                emit({"ok": True, "dry_run": True, "step": i, "title": step["title"]})
    finally:
        if backend:
            backend.close()

    steps_json = out_dir / "steps.json"
    fresh_steps = [p[0] for p in selected]
    fresh_results = [r for r in build_results(plan, values)
                     if args.start_step <= r["after_step"] <= end]
    if args.start_step > 1 and steps_json.exists():
        old = json.loads(steps_json.read_text(encoding="utf-8"))
        fresh_steps = [s for s in old.get("steps", [])
                       if not (args.start_step <= s.get("id", 0) <= end)] + fresh_steps
        fresh_steps.sort(key=lambda s: s.get("id", 0))
        fresh_results = [r for r in old.get("results", [])
                         if not (args.start_step <= r.get("after_step", 0) <= end)] + fresh_results
    fresh_results.sort(key=lambda r: r["after_step"])
    data = {
        "title": fmt(target.get("title", target.get("software", "软件操作教程")), values),
        "subtitle": fmt(target.get("subtitle", ""), values),
        "software": fmt(f"{target.get('software','')} {target.get('version','')}".strip(), values),
        "goal": fmt(target.get("goal", ""), values),
        "output": fmt(target.get("output", "教程.pptx"), values),
        "steps": fresh_steps,
        "results": fresh_results,
    }
    steps_json.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    emit({"ok": True, "action": "steps.json", "path": str(steps_json),
          "steps": len(data["steps"]), "results": len(data["results"]),
          "mode": target.get("mode", "desktop"), "dry_run": bool(args.dry_run)})

    if args.build and not args.dry_run:
        subprocess.run([sys.executable, str(SCRIPTS / "validate_steps.py"), str(steps_json)], check=True)
        out_ppt = out_dir / (target.get("output") or "教程.pptx")
        subprocess.run([sys.executable, str(SCRIPTS / "build_tutorial_ppt.py"),
                        str(steps_json), "--output", str(out_ppt)], check=True)
        emit({"ok": True, "action": "build", "pptx": str(out_ppt)})
    return 0


if __name__ == "__main__":
    sys.exit(main())
