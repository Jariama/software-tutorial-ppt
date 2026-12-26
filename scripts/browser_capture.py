#!/usr/bin/env python3
"""Browser capture backend for software-tutorial-ppt (Playwright, DOM-level).

Two ways to use it:

1. Import as a library:
       from browser_capture import BrowserSession
       session = BrowserSession(browser_cfg, completion_cfg)
       session.start()
       session.click("send")          # named locator from the target config
       session.capture("step01_before.png")
       box = session.box("send")     # normalized [x, y, w, h] for yellow boxes
       session.wait_result()
       session.stop()

2. Long-lived JSON-line session (used by capture_session.py):
       python scripts/browser_capture.py serve --target <target.json>
   Reads one JSON command per line from stdin, writes one JSON result per line.
   Commands: capture, click, type, hotkey, wait, wait_result, box, goto,
             focus, windows, quit.

   Standalone helper:
       python scripts/browser_capture.py check

All output is JSON lines so it can be parsed by an orchestrator. Playwright is
an OPTIONAL dependency: `pip install playwright` and use a locally installed
Edge/Chrome via channel (no `playwright install` download needed), or supply
`executable_path` in the target config. Never fabricate screenshots: when the
browser cannot start, this script fails loudly with a clear message.
"""

import argparse
import json
import re
import sys
import time
from pathlib import Path

try:
    from playwright.sync_api import sync_playwright
    HAS_PLAYWRIGHT = True
except ImportError:
    HAS_PLAYWRIGHT = False

try:
    from PIL import Image
    HAS_PIL = True
except ImportError:
    HAS_PIL = False


def emit(payload):
    print(json.dumps(payload, ensure_ascii=False), flush=True)
    return 0 if payload.get("ok", False) else 1


def require_playwright():
    if not HAS_PLAYWRIGHT:
        raise RuntimeError(
            "缺少可选依赖 playwright：先执行 python -m pip install playwright；"
            "本机已装 Edge/Chrome 时用 channel 启动，无需 playwright install 下载浏览器"
        )


def load_target(path):
    return json.loads(Path(path).read_text(encoding="utf-8"))


class BrowserSession:
    """One Playwright page kept alive across steps, with DOM-level locators."""

    def __init__(self, browser_cfg, completion_cfg=None, screen=None, base_dir=None):
        self.cfg = browser_cfg or {}
        self.completion = completion_cfg or {"type": "fixed", "wait": 1.0}
        self.screen = screen or self.cfg.get("viewport") or [1440, 900]
        self.locators = self.cfg.get("locators", {})
        self.base_dir = Path(base_dir) if base_dir else Path(__file__).resolve().parent.parent
        self.download_dir = Path(self.cfg.get("download_dir") or self.base_dir / "downloads")
        self.downloads = []
        self._pw = None
        self._browser = None
        self._context = None
        self._page = None

    @property
    def page(self):
        if self._page is None:
            raise RuntimeError("浏览器会话尚未启动，请先调用 start()")
        return self._page

    def start(self):
        require_playwright()
        self._pw = sync_playwright().start()
        channel = self.cfg.get("channel", "msedge")
        headless = bool(self.cfg.get("headless", False))
        kwargs = {"headless": headless}
        if self.cfg.get("executable_path"):
            kwargs["executable_path"] = self.cfg["executable_path"]
        elif channel in ("msedge", "chrome", "chromium"):
            kwargs["channel"] = channel
        viewport = {"width": int(self.screen[0]), "height": int(self.screen[1])}
        try:
            self._browser = self._pw.chromium.launch(**kwargs)
            self._context = self._browser.new_context(viewport=viewport,
                                                       device_scale_factor=1,
                                                       accept_downloads=True)
            self._page = self._context.new_page()
            self._page.set_default_timeout(int(self.cfg.get("timeout", 10000)))
            self.download_dir.mkdir(parents=True, exist_ok=True)
            self._page.on("download", self._on_download)
            if self.cfg.get("start_url"):
                self._page.goto(self._start_url(), wait_until="domcontentloaded")
                ready = self.cfg.get("ready_selector")
                if ready:
                    self._page.wait_for_selector(ready, state="visible",
                                                 timeout=int(self.cfg.get("ready_timeout", 60000)))
                self._page.wait_for_timeout(int(self.cfg.get("settle", 800)))
        except Exception as exc:
            self.stop()
            raise RuntimeError(f"浏览器启动失败（channel={channel}）：{exc}") from exc
        return {"ok": True, "action": "start", "url": self._page.url,
                "viewport": list(self.screen), "channel": channel}

    def _start_url(self):
        """A local HTML path is resolved to a file:// URL so configs stay portable."""
        url = str(self.cfg["start_url"])
        if re.match(r"^(https?|file|data|about):", url, re.I):
            return url
        p = Path(url)
        if not p.is_absolute():
            skill_root = Path(__file__).resolve().parent.parent
            for base in (self.base_dir, self.base_dir / "assets", skill_root / "assets"):
                cand = base / p
                if cand.is_file():
                    p = cand
                    break
        if not p.is_file():
            raise FileNotFoundError(f"找不到本地演示页面：{url}")
        return p.resolve().as_uri()

    def _on_download(self, download):
        """Keep real exported files so result pages can cite actual deliverables."""
        dest = self.download_dir / download.suggested_filename
        try:
            download.save_as(str(dest))
            self.downloads.append(str(dest))
        except Exception as exc:
            self.downloads.append(f"下载保存失败：{download.suggested_filename}（{exc}）")

    def stop(self):
        for closer in (self._context, self._browser, self._pw):
            try:
                if closer is not None:
                    closer.close() if hasattr(closer, "close") else closer.stop()
            except Exception:
                pass
        self._context = self._browser = self._pw = self._page = None
        return {"ok": True, "action": "stop"}

    def locator(self, at):
        """Resolve a named locator or a raw selector into a Playwright locator.

        `first: true` is useful for apps (e.g. draw.io) whose sidebar duplicates
        recently used shapes under a second, identical DOM subtree.
        """
        spec = self.locators.get(at, at) if isinstance(at, str) else at
        loc = None
        if isinstance(spec, dict):
            if spec.get("selector"):
                loc = self.page.locator(spec["selector"])
            elif spec.get("role"):
                kw = {"name": spec["name"]} if spec.get("name") else {}
                loc = self.page.get_by_role(spec["role"], **kw)
            elif spec.get("text"):
                loc = self.page.get_by_text(spec["text"], exact=bool(spec.get("exact")))
            elif spec.get("label"):
                loc = self.page.get_by_label(spec["label"])
            else:
                raise ValueError(f"无法解析的定位器：{spec}")
            if spec.get("first"):
                loc = loc.first
        elif isinstance(spec, str):
            loc = self.page.locator(spec)
        else:
            raise ValueError(f"不支持的定位器：{at!r}")
        return loc

    def box(self, at):
        """Normalized [x, y, w, h] of a DOM element, for native yellow boxes."""
        b = self.locator(at).bounding_box()
        if not b:
            return None
        w, h = float(self.screen[0]), float(self.screen[1])
        return [round(b["x"] / w, 4), round(b["y"] / h, 4),
                round(b["width"] / w, 4), round(b["height"] / h, 4)]

    def capture(self, out_path, delay=None):
        if delay:
            time.sleep(float(delay))
        out = Path(out_path).resolve()
        out.parent.mkdir(parents=True, exist_ok=True)
        self.page.screenshot(path=str(out), full_page=bool(self.cfg.get("full_page", False)))
        info = {"ok": True, "action": "capture", "path": str(out)}
        if HAS_PIL:
            with Image.open(out) as im:
                info["size"] = list(im.size)
        return info

    def click(self, at, wait=0.4, double=False, modifiers=None):
        loc = self.locator(at)
        box = loc.bounding_box()
        mods = list(modifiers or [])
        if double:
            loc.dblclick(modifiers=mods)
        else:
            loc.click(modifiers=mods)
        time.sleep(float(wait))
        return {"ok": True, "action": "click", "at": at, "box": box,
                "modifiers": mods, "downloads": list(self.downloads)}

    def type_text(self, text, at=None, wait=0.3, clear=False):
        if at:
            loc = self.locator(at)
            if clear:
                loc.fill("")
            loc.fill(str(text))
        else:
            self.page.keyboard.type(str(text))
        time.sleep(float(wait))
        return {"ok": True, "action": "type", "length": len(str(text)), "at": at}

    def hotkey(self, keys):
        self.page.keyboard.press(keys)
        return {"ok": True, "action": "hotkey", "keys": keys}

    def goto(self, url, wait=0.8):
        self.page.goto(url, wait_until="domcontentloaded")
        time.sleep(float(wait))
        return {"ok": True, "action": "goto", "url": self.page.url}

    def wait(self, seconds):
        time.sleep(float(seconds))
        return {"ok": True, "action": "wait", "seconds": float(seconds)}

    def _completion_reached(self):
        c = self.completion
        kind = c.get("type", "fixed")
        if kind == "fixed":
            return True
        if kind == "selector_gone":
            loc = self.page.locator(c["selector"])
            return loc.count() == 0 or not loc.first.is_visible()
        if kind == "selector_present":
            loc = self.page.locator(c["selector"])
            return loc.count() > 0 and loc.first.is_visible()
        if kind == "text":
            try:
                txt = self.page.locator(c["selector"]).inner_text()
            except Exception:
                return False
            expect = c.get("equals") or c.get("contains")
            return (txt.strip() == expect) if c.get("equals") else (expect in txt)
        if kind == "pixel" and HAS_PIL:
            probe = Path(c.get("probe", "_browser_probe.png"))
            self.capture(probe, delay=0)
            with Image.open(probe) as im:
                im = im.convert("RGB").crop(tuple(c["box"]))
                dark = sum(1 for r, g, b in im.getdata() if max(r, g, b) < 90)
            try:
                probe.unlink()
            except OSError:
                pass
            return dark <= int(c.get("threshold", 60))
        raise ValueError(f"不支持的完成判据类型：{kind}")

    def wait_result(self):
        """Poll a DOM/pixel completion signal; never treat 'in progress' as done."""
        c = self.completion
        if c.get("type", "fixed") == "fixed":
            return self.wait(c.get("wait", 2.0))
        min_wait = float(c.get("min_wait", 5.0))
        max_wait = float(c.get("max_wait", 180.0))
        poll = float(c.get("poll", 2.0))
        stable = int(c.get("stable_checks", 2))
        t0 = time.time()
        streak = 0
        while time.time() - t0 < max_wait:
            elapsed = time.time() - t0
            if elapsed >= min_wait and self._completion_reached():
                streak += 1
                if streak >= stable:
                    return {"ok": True, "action": "wait_result",
                            "waited": round(elapsed, 1), "checks": streak}
            else:
                streak = 0
            time.sleep(poll)
        return {"ok": False, "action": "wait_result",
                "error": f"等待完成超时（{max_wait}s），结果截图不可当作已完成",
                "waited": round(time.time() - t0, 1)}

    def handle(self, cmd):
        name = cmd.get("cmd")
        try:
            if name == "capture":
                return self.capture(cmd["out"], cmd.get("delay"))
            if name == "click":
                return self.click(cmd["at"], cmd.get("wait", 0.4), cmd.get("double", False),
                                  cmd.get("modifiers"))
            if name == "type":
                return self.type_text(cmd["text"], cmd.get("at"), cmd.get("wait", 0.3),
                                      cmd.get("clear", False))
            if name == "hotkey":
                return self.hotkey(cmd["keys"])
            if name == "goto":
                return self.goto(cmd["url"], cmd.get("wait", 0.8))
            if name == "wait":
                return self.wait(cmd.get("seconds", 1.0))
            if name == "wait_result":
                return self.wait_result()
            if name == "box":
                return {"ok": True, "action": "box", "at": cmd["at"],
                        "normalized": self.box(cmd["at"])}
            if name == "windows":
                return {"ok": True, "action": "windows",
                        "titles": [self.page.title()], "url": self.page.url}
            if name == "downloads":
                return {"ok": True, "action": "downloads", "files": list(self.downloads),
                        "dir": str(self.download_dir)}
            if name == "focus":
                self.page.bring_to_front()
                return {"ok": True, "action": "focus"}
            if name == "quit":
                return self.stop()
            return {"ok": False, "error": f"未知命令：{name}"}
        except Exception as exc:
            return {"ok": False, "cmd": name, "error": str(exc)}


def serve(target_path):
    target = load_target(target_path)
    browser_cfg = dict(target.get("browser") or {})
    browser_cfg["locators"] = target.get("locators", {})
    base_dir = Path(target_path).resolve().parent
    dl = browser_cfg.get("download_dir")
    if dl:
        p = Path(dl)
        browser_cfg["download_dir"] = str(p if p.is_absolute() else (base_dir / p).resolve())
    session = BrowserSession(browser_cfg, target.get("completion"),
                             target.get("screen"), base_dir=base_dir)
    try:
        started = session.start()
    except Exception as exc:
        emit({"ok": False, "error": str(exc)})
        return 1
    emit(started)
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            cmd = json.loads(line)
        except Exception as exc:
            emit({"ok": False, "error": f"命令不是合法 JSON：{exc}"})
            continue
        result = session.handle(cmd)
        emit(result)
        if cmd.get("cmd") == "quit":
            return 0
    session.stop()
    return 0


def main():
    if sys.platform == "win32" and hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="cmd", required=True)
    sub.add_parser("check", help="Check Playwright and browser availability")
    p_serve = sub.add_parser("serve", help="Start a long-lived JSON-line browser session")
    p_serve.add_argument("--target", required=True)
    args = parser.parse_args()

    if args.cmd == "check":
        return emit({"ok": HAS_PLAYWRIGHT, "playwright": HAS_PLAYWRIGHT,
                     "hint": "缺少时执行 python -m pip install playwright；"
                             "本机 Edge/Chrome 可用 channel 启动，无需下载浏览器"})
    return serve(args.target)


if __name__ == "__main__":
    sys.exit(main())
