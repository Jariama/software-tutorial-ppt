#!/usr/bin/env python3
"""Windows local capture and input helper for software-tutorial-ppt.

Runs entirely on the local machine with no user involvement in taking screenshots.
All commands print a single JSON line to stdout for easy parsing.

Subcommands:
  windows                          List visible top-level windows
  capture                          Take a screenshot (full screen or a window)
  before --step N --dir DIR        Take step N's "before" screenshot
  after  --step N --dir DIR        Take step N's "after" screenshot
  focus  --window TEXT             Bring a matching window to the foreground
  click  X Y [--button left|right|middle] [--double]
  type   TEXT                      Type text including Chinese characters
  hotkey COMBO                     E.g. ctrl+s, alt+f4, enter
  wait   SECONDS                   Wait for the UI to settle

Common options for capture/before/after:
  --window TEXT   Capture only the matching window's rectangle
  --out PATH      Output PNG path (capture only)
  --delay SECONDS Seconds to wait before capturing (default 0.4)
"""

import argparse
import ctypes
import json
import sys
import time
from ctypes import wintypes
from pathlib import Path

if sys.platform != "win32":
    print(json.dumps({"ok": False, "error": "本脚本仅支持 Windows 本机截图与操作"}, ensure_ascii=False))
    sys.exit(1)

# Enable per-monitor DPI awareness before any screen measurement or capture,
# so Win32 coordinates and captured pixels use the same coordinate space.
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

from PIL import ImageGrab  # noqa: E402

user32 = ctypes.windll.user32
ULONG_PTR = ctypes.c_ulonglong if ctypes.sizeof(ctypes.c_void_p) == 8 else ctypes.c_ulong

VK = {
    "ctrl": 0x11, "alt": 0x12, "shift": 0x10, "win": 0x5B,
    "enter": 0x0D, "return": 0x0D, "tab": 0x09, "esc": 0x1B, "escape": 0x1B,
    "backspace": 0x08, "space": 0x20, "delete": 0x2E, "del": 0x2E,
    "home": 0x24, "end": 0x23, "pageup": 0x21, "pagedown": 0x22,
    "up": 0x26, "down": 0x28, "left": 0x25, "right": 0x27,
}
for _i in range(1, 13):
    VK[f"f{_i}"] = 0x6F + _i
for _c in range(ord("A"), ord("Z") + 1):
    VK[chr(_c).lower()] = _c
for _d in range(10):
    VK[str(_d)] = 0x30 + _d

KEYEVENTF_KEYUP = 0x0002
KEYEVENTF_UNICODE = 0x0004
MOUSEEVENTF_LEFTDOWN = 0x0002
MOUSEEVENTF_LEFTUP = 0x0004
MOUSEEVENTF_RIGHTDOWN = 0x0008
MOUSEEVENTF_RIGHTUP = 0x0010
MOUSEEVENTF_MIDDLEDOWN = 0x0020
MOUSEEVENTF_MIDDLEUP = 0x0040
SW_RESTORE = 9


class MOUSEINPUT(ctypes.Structure):
    _fields_ = [("dx", wintypes.LONG), ("dy", wintypes.LONG), ("mouseData", wintypes.DWORD),
                ("dwFlags", wintypes.DWORD), ("time", wintypes.DWORD), ("dwExtraInfo", ULONG_PTR)]


class KEYBDINPUT(ctypes.Structure):
    _fields_ = [("wVk", wintypes.WORD), ("wScan", wintypes.WORD), ("dwFlags", wintypes.DWORD),
                ("time", wintypes.DWORD), ("dwExtraInfo", ULONG_PTR)]


class HARDWAREINPUT(ctypes.Structure):
    _fields_ = [("uMsg", wintypes.DWORD), ("wParamL", wintypes.WORD), ("wParamH", wintypes.WORD)]


class INPUT_UNION(ctypes.Union):
    _fields_ = [("mi", MOUSEINPUT), ("ki", KEYBDINPUT), ("hi", HARDWAREINPUT)]


class INPUT(ctypes.Structure):
    _anonymous_ = ("u",)
    _fields_ = [("type", wintypes.DWORD), ("u", INPUT_UNION)]


def emit(payload):
    print(json.dumps(payload, ensure_ascii=False))
    return 0 if payload.get("ok", False) else 1


def list_windows():
    result = []

    @ctypes.WINFUNCTYPE(ctypes.c_bool, wintypes.HWND, wintypes.LPARAM)
    def callback(hwnd, _):
        if not user32.IsWindowVisible(hwnd):
            return True
        length = user32.GetWindowTextLengthW(hwnd)
        if length <= 0:
            return True
        buf = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(hwnd, buf, length + 1)
        title = buf.value.strip()
        if not title:
            return True
        rect = wintypes.RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(rect))
        result.append({
            "hwnd": int(hwnd),
            "title": title,
            "rect": [rect.left, rect.top, rect.right, rect.bottom],
        })
        return True

    user32.EnumWindows(callback, 0)
    return result


def find_window(pattern):
    wins = list_windows()
    for w in wins:
        if w["title"].lower() == pattern.lower():
            return w, wins
    for w in wins:
        if pattern.lower() in w["title"].lower():
            return w, wins
    return None, wins


def focus_window(hwnd):
    # Only restore minimized windows; SW_RESTORE on a maximized window
    # would un-maximize it and change the capture geometry.
    if user32.IsIconic(hwnd):
        user32.ShowWindow(hwnd, SW_RESTORE)
    ok = user32.SetForegroundWindow(hwnd)
    if not ok:
        # Work around Windows foreground lock via a harmless Alt tap.
        user32.keybd_event(0x12, 0, 0, 0)
        user32.keybd_event(0x12, 0, KEYEVENTF_KEYUP, 0)
        ok = user32.SetForegroundWindow(hwnd)
    return bool(ok)


def clamp_bbox(rect):
    sw, sh = user32.GetSystemMetrics(0), user32.GetSystemMetrics(1)
    left = max(0, rect[0])
    top = max(0, rect[1])
    right = min(sw, rect[2])
    bottom = min(sh, rect[3])
    if right <= left or bottom <= top:
        return None
    return (left, top, right, bottom)


def take_capture(out_path, window_pattern=None, delay=0.4):
    if delay > 0:
        time.sleep(delay)
    bbox = None
    title = None
    if window_pattern:
        win, wins = find_window(window_pattern)
        if win is None:
            titles = [w["title"] for w in wins[:15]]
            return {"ok": False, "error": f"未找到标题包含「{window_pattern}」的窗口", "visible_windows": titles}
        focus_window(win["hwnd"])
        time.sleep(0.15)
        bbox = clamp_bbox(win["rect"])
        title = win["title"]
        if bbox is None:
            return {"ok": False, "error": f"窗口「{title}」不在可见屏幕范围内"}
    im = ImageGrab.grab(bbox=bbox)
    out = Path(out_path).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    im.save(str(out))
    return {
        "ok": True,
        "path": str(out),
        "size": list(im.size),
        "window": title,
        "bbox": list(bbox) if bbox else None,
    }


def send_input(items):
    arr = (INPUT * len(items))(*items)
    return user32.SendInput(len(items), arr, ctypes.sizeof(INPUT))


def click(x, y, button="left", double=False):
    user32.SetCursorPos(int(x), int(y))
    time.sleep(0.05)
    flags = {
        "left": (MOUSEEVENTF_LEFTDOWN, MOUSEEVENTF_LEFTUP),
        "right": (MOUSEEVENTF_RIGHTDOWN, MOUSEEVENTF_RIGHTUP),
        "middle": (MOUSEEVENTF_MIDDLEDOWN, MOUSEEVENTF_MIDDLEUP),
    }.get(button)
    if flags is None:
        return {"ok": False, "error": f"不支持的鼠标按键：{button}"}
    down, up = flags
    repeats = 2 if double else 1
    for _ in range(repeats):
        user32.mouse_event(down, 0, 0, 0, 0)
        user32.mouse_event(up, 0, 0, 0, 0)
        if double:
            time.sleep(0.06)
    return {"ok": True, "action": "click", "x": int(x), "y": int(y), "button": button, "double": double}


def type_text(text):
    for ch in text:
        if ch == "\n":
            user32.keybd_event(0x0D, 0, 0, 0)
            user32.keybd_event(0x0D, 0, KEYEVENTF_KEYUP, 0)
            continue
        code = ord(ch)
        items = [
            INPUT(type=1, ki=KEYBDINPUT(0, code, KEYEVENTF_UNICODE, 0, 0)),
            INPUT(type=1, ki=KEYBDINPUT(0, code, KEYEVENTF_UNICODE | KEYEVENTF_KEYUP, 0, 0)),
        ]
        send_input(items)
        time.sleep(0.01)
    return {"ok": True, "action": "type", "length": len(text)}


def hotkey(combo):
    parts = [p.strip().lower() for p in combo.split("+") if p.strip()]
    mods = [VK[p] for p in parts[:-1] if p in VK]
    key_name = parts[-1]
    if key_name not in VK:
        return {"ok": False, "error": f"未知按键：{key_name}"}
    key = VK[key_name]
    for vk in mods:
        user32.keybd_event(vk, 0, 0, 0)
    user32.keybd_event(key, 0, 0, 0)
    time.sleep(0.03)
    user32.keybd_event(key, 0, KEYEVENTF_KEYUP, 0)
    for vk in reversed(mods):
        user32.keybd_event(vk, 0, KEYEVENTF_KEYUP, 0)
    return {"ok": True, "action": "hotkey", "combo": combo}


def main():
    if sys.platform == "win32" and hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser(description="Windows local capture and input helper")
    sub = parser.add_subparsers(dest="cmd", required=True)

    sub.add_parser("windows", help="List visible windows")

    p_cap = sub.add_parser("capture", help="Take a screenshot")
    p_cap.add_argument("--out", required=True)
    p_cap.add_argument("--window", default=None)
    p_cap.add_argument("--delay", type=float, default=0.4)

    for phase in ("before", "after"):
        p = sub.add_parser(phase, help=f"Take step screenshot ({phase})")
        p.add_argument("--step", type=int, required=True)
        p.add_argument("--dir", default="screenshots")
        p.add_argument("--window", default=None)
        p.add_argument("--delay", type=float, default=0.4)

    p_focus = sub.add_parser("focus", help="Activate a window")
    p_focus.add_argument("--window", required=True)

    p_click = sub.add_parser("click", help="Click at screen coordinates")
    p_click.add_argument("x", type=int)
    p_click.add_argument("y", type=int)
    p_click.add_argument("--button", default="left")
    p_click.add_argument("--double", action="store_true")

    p_type = sub.add_parser("type", help="Type text")
    p_type.add_argument("text")

    p_hot = sub.add_parser("hotkey", help="Send a hotkey combo")
    p_hot.add_argument("combo")

    p_wait = sub.add_parser("wait", help="Wait for UI to settle")
    p_wait.add_argument("seconds", type=float)

    args = parser.parse_args()

    if args.cmd == "windows":
        return emit({"ok": True, "windows": list_windows()})
    if args.cmd == "capture":
        return emit(take_capture(args.out, args.window, args.delay))
    if args.cmd in ("before", "after"):
        out = Path(args.dir) / f"step{args.step:02d}_{args.cmd}.png"
        return emit(take_capture(out, args.window, args.delay))
    if args.cmd == "focus":
        win, wins = find_window(args.window)
        if win is None:
            return emit({"ok": False, "error": f"未找到窗口：{args.window}",
                         "visible_windows": [w["title"] for w in wins[:15]]})
        ok = focus_window(win["hwnd"])
        return emit({"ok": bool(ok), "window": win["title"], "hwnd": win["hwnd"]})
    if args.cmd == "click":
        return emit(click(args.x, args.y, args.button, args.double))
    if args.cmd == "type":
        return emit(type_text(args.text))
    if args.cmd == "hotkey":
        return emit(hotkey(args.combo))
    if args.cmd == "wait":
        time.sleep(args.seconds)
        return emit({"ok": True, "action": "wait", "seconds": args.seconds})
    return emit({"ok": False, "error": f"未知命令：{args.cmd}"})


if __name__ == "__main__":
    sys.exit(main())
