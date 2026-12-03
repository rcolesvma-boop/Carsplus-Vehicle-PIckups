#!/usr/bin/env python3
"""Inspect the currently open CarsPlus desktop window using pywinauto (UIA backend)
and dump its top-level menus, active tabs, MDI child forms, and visible controls
to ``carsplus_ui_map.txt``.

Usage (Windows):
    .\\.venv\\Scripts\\python.exe inspect_carsplus_uia.py
    .\\.venv\\Scripts\\python.exe inspect_carsplus_uia.py --output carsplus_ui_map.txt
    .\\.venv\\Scripts\\python.exe inspect_carsplus_uia.py --title-re ".*CarsPlus.*Valley Motor Auctions.*"
"""

from __future__ import annotations

import argparse
import io
import re
import sys
from contextlib import redirect_stdout
from datetime import datetime
from pathlib import Path
from typing import Any, List, Optional, Tuple


DEFAULT_TITLE_RE = r".*CarsPlus.*Valley Motor Auctions.*"
DEFAULT_OUTPUT = Path("carsplus_ui_map.txt")


def _safe_str(fn: Any, default: str = "") -> str:
    try:
        val = fn()
        return "" if val is None else str(val).strip()
    except Exception:
        return default


def _safe_rect(ctrl: Any) -> Optional[Tuple[int, int, int, int]]:
    try:
        r = ctrl.rectangle()
        return int(r.left), int(r.top), int(r.right), int(r.bottom)
    except Exception:
        return None


def _dump_win32_menu_tree(menu_items: List[Any], indent: int = 0) -> List[str]:
    lines: List[str] = []
    prefix = "  " * indent
    for item in menu_items:
        try:
            text = (item.text() or "").strip()
            item_id = getattr(item, "item_id", lambda: None)()
            enabled = getattr(item, "is_enabled", lambda: True)()
            if not text:
                continue
            state = "" if enabled else " [DISABLED]"
            lines.append(f"{prefix}- {text!r} (id={item_id}){state}")
            sub = item.sub_menu()
            if sub is not None:
                sub_items = sub.items()
                if sub_items:
                    lines.extend(_dump_win32_menu_tree(sub_items, indent=indent + 1))
        except Exception:
            continue
    return lines


def _collect_uia_menus(main_win: Any) -> List[str]:
    lines: List[str] = []
    try:
        menu_bars = main_win.descendants(control_type="MenuBar")
        for idx, mb in enumerate(menu_bars):
            mb_name = _safe_str(lambda: mb.window_text())
            lines.append(f"UIA MenuBar #{idx}: name={mb_name!r}")
            for mi in mb.descendants(control_type="MenuItem"):
                name = _safe_str(lambda: mi.window_text())
                auto_id = _safe_str(lambda: mi.element_info.automation_id)
                rect = _safe_rect(mi)
                if name:
                    lines.append(f"  - {name!r} | auto_id={auto_id!r} | rect={rect}")
    except Exception as exc:
        lines.append(f"  [UIA MenuBar scan note: {exc}]")
    return lines


def _collect_tabs(main_win: Any, main_rect: Optional[Tuple[int, int, int, int]]) -> List[str]:
    lines: List[str] = []
    seen_handles: set[int] = set()

    # 1) Standard UIA Tab & TabItem controls
    try:
        for ctrl in main_win.descendants(control_type="Tab"):
            handle = int(getattr(ctrl, "handle", 0) or 0)
            if handle:
                seen_handles.add(handle)
            name = _safe_str(lambda: ctrl.window_text())
            cls = _safe_str(lambda: ctrl.element_info.class_name)
            rect = _safe_rect(ctrl)
            lines.append(f"TabControl: name={name!r} class={cls!r} handle={hex(handle) if handle else None} rect={rect}")
            for ti in ctrl.descendants(control_type="TabItem"):
                ti_name = _safe_str(lambda: ti.window_text())
                selected = ""
                try:
                    selected = f" selected={ti.is_selected()}"
                except Exception:
                    pass
                lines.append(f"  - TabItem: {ti_name!r}{selected} rect={_safe_rect(ti)}")
    except Exception as exc:
        lines.append(f"  [UIA Tab scan note: {exc}]")

    # 2) VB6 SSTabCtlWndClass / SysTabControl32 (often exposed as Pane/Custom under UIA)
    try:
        for ctrl in main_win.descendants():
            cls = _safe_str(lambda: ctrl.element_info.class_name)
            if cls not in ("SSTabCtlWndClass", "SysTabControl32"):
                continue
            handle = int(getattr(ctrl, "handle", 0) or 0)
            if handle and handle in seen_handles:
                continue
            if handle:
                seen_handles.add(handle)
            rect = _safe_rect(ctrl)
            rel = ""
            if rect and main_rect:
                rel = f" rel=(x={rect[0]-main_rect[0]}, y={rect[1]-main_rect[1]}, w={rect[2]-rect[0]}, h={rect[3]-rect[1]})"
            vis = _safe_str(lambda: ctrl.is_visible())
            lines.append(
                f"Legacy Tab Strip ({cls}): handle={hex(handle) if handle else None} visible={vis} rect={rect}{rel}"
            )
    except Exception as exc:
        lines.append(f"  [Legacy Tab scan note: {exc}]")

    if not lines:
        lines.append("(No active tab controls currently visible.)")
    return lines


def _collect_visible_controls(
    container: Any,
    parent_rect: Optional[Tuple[int, int, int, int]],
) -> List[str]:
    rows: List[Tuple[int, int, str]] = []
    try:
        descendants = container.descendants()
    except Exception as exc:
        return [f"  [Failed to enumerate descendants: {exc}]"]

    for ctrl in descendants:
        try:
            if not ctrl.is_visible():
                continue
        except Exception:
            continue

        rect = _safe_rect(ctrl)
        if rect is None:
            continue
        w = rect[2] - rect[0]
        h = rect[3] - rect[1]
        if w <= 0 or h <= 0:
            continue

        rel_x = rect[0] - parent_rect[0] if parent_rect else rect[0]
        rel_y = rect[1] - parent_rect[1] if parent_rect else rect[1]
        # Skip offscreen VB6 SSTab controls parked around x = -5000
        if rel_x < -200:
            continue

        ctype = _safe_str(lambda: ctrl.element_info.control_type)
        cls = _safe_str(lambda: ctrl.element_info.class_name)
        name = _safe_str(lambda: ctrl.window_text())
        auto_id = _safe_str(lambda: ctrl.element_info.automation_id)
        cid = _safe_str(lambda: ctrl.control_id())
        enabled = _safe_str(lambda: ctrl.is_enabled())
        val = ""
        try:
            if hasattr(ctrl, "get_value"):
                val = (ctrl.get_value() or "").strip()
        except Exception:
            pass
        val_part = f" value={val!r}" if val and val != name else ""

        line = (
            f"  (y={rel_y:4d}, x={rel_x:4d}, {w:4d}x{h:<3d}) "
            f"[{ctype or '?':<12}] cls={cls!r:<26} cid={cid:<6} auto_id={auto_id!r:<12} "
            f"en={enabled:<5} name={name!r}{val_part}"
        )
        rows.append((rel_y, rel_x, line))

    rows.sort(key=lambda r: (r[0], r[1]))
    return [r[2] for r in rows] if rows else ["  (No visible onscreen controls found.)"]


def inspect_carsplus(
    title_re: str = DEFAULT_TITLE_RE,
    output_path: Path = DEFAULT_OUTPUT,
    tree_depth: Optional[int] = None,
) -> Path:
    if sys.platform != "win32":
        raise RuntimeError(
            "inspect_carsplus_uia.py must be run on Windows where CarsPlus is open (pywinauto UIA backend)."
        )

    from pywinauto import Application, Desktop  # type: ignore[import-not-found]

    # Locate the currently open CarsPlus window via UIA backend
    uia_desktop = Desktop(backend="uia")
    matching_wins = []
    for w in uia_desktop.windows(visible_only=True):
        t = _safe_str(lambda: w.window_text())
        if re.search(title_re, t, re.IGNORECASE):
            matching_wins.append(w)

    if not matching_wins:
        raise RuntimeError(
            f"No visible CarsPlus window matched title regex {title_re!r}. "
            "Make sure CarsPlus is open and not hidden."
        )

    target_win = matching_wins[0]
    hwnd = int(target_win.handle)
    title = _safe_str(lambda: target_win.window_text())
    pid = int(target_win.process_id())

    try:
        if target_win.is_minimized():
            target_win.restore()
    except Exception:
        pass

    uia_app = Application(backend="uia").connect(process=pid)
    uia_main = uia_app.window(handle=hwnd)
    main_rect = _safe_rect(uia_main)

    # Connect a companion Win32 handle on the same PID to read VB6 classic menu trees cleanly
    win32_main = None
    try:
        win32_app = Application(backend="win32").connect(process=pid)
        win32_main = win32_app.window(handle=hwnd)
    except Exception:
        win32_main = None

    lines: List[str] = [
        "================================================================================",
        "CarsPlus UI Inspection Map (pywinauto UIA backend + VB6 menu companion)",
        f"Timestamp : {datetime.now().isoformat(timespec='seconds')}",
        f"Title     : {title}",
        f"Handle    : {hex(hwnd)}",
        f"PID       : {pid}",
        f"Class     : {_safe_str(lambda: target_win.element_info.class_name)}",
        f"Rect      : {main_rect}",
        "================================================================================",
        "",
        "--------------------------------------------------------------------------------",
        "1. TOP-LEVEL MENUS (UIA MenuBar)",
        "--------------------------------------------------------------------------------",
    ]
    lines.extend(_collect_uia_menus(uia_main))

    lines.extend(
        [
            "",
            "--------------------------------------------------------------------------------",
            "1b. FULL MENU HIERARCHY (Win32 classic VB6 menu fallback)",
            "--------------------------------------------------------------------------------",
        ]
    )
    if win32_main is not None:
        try:
            menu = win32_main.menu()
            if menu is not None:
                lines.extend(_dump_win32_menu_tree(menu.items()))
            else:
                lines.append("(No classic Win32 menu attached.)")
        except Exception as exc:
            lines.append(f"(Win32 menu read failed: {exc})")
    else:
        lines.append("(Win32 companion connection unavailable.)")

    lines.extend(
        [
            "",
            "--------------------------------------------------------------------------------",
            "2. ACTIVE TABS / TAB STRIPS",
            "--------------------------------------------------------------------------------",
        ]
    )
    lines.extend(_collect_tabs(uia_main, main_rect))

    lines.extend(
        [
            "",
            "--------------------------------------------------------------------------------",
            "3. VISIBLE MDI CHILD FORMS & MODAL WINDOWS (sorted by y, x)",
            "--------------------------------------------------------------------------------",
        ]
    )
    # Inspect any visible top-level dialogs / popups belonging to the same CarsPlus PID
    try:
        for top_w in uia_app.windows(visible_only=True):
            top_h = int(top_w.handle)
            top_title = _safe_str(lambda: top_w.window_text())
            top_cls = _safe_str(lambda: top_w.element_info.class_name)
            top_rect = _safe_rect(top_w)
            if top_h == hwnd:
                # Inside main MDI frame, look for visible VB6 MDI child forms (ThunderRT6FormDC)
                mdi_children = []
                for desc in uia_main.descendants():
                    try:
                        if _safe_str(lambda: desc.element_info.class_name) == "ThunderRT6FormDC" and desc.is_visible():
                            mdi_children.append(desc)
                    except Exception:
                        continue
                if mdi_children:
                    for ch in mdi_children:
                        ch_title = _safe_str(lambda: ch.window_text())
                        ch_rect = _safe_rect(ch)
                        ch_h = int(getattr(ch, "handle", 0) or 0)
                        lines.append(
                            f"\n[MDI Child Form] title={ch_title!r} class='ThunderRT6FormDC' "
                            f"handle={hex(ch_h) if ch_h else None} rect={ch_rect}"
                        )
                        lines.extend(_collect_visible_controls(ch, ch_rect))
                else:
                    lines.append(f"\n[Main Window Controls] title={top_title!r} class={top_cls!r} rect={top_rect}")
                    lines.extend(_collect_visible_controls(uia_main, top_rect))
            else:
                if top_cls.lower() in {"tooltips_class32", "ime", "msctfime ui"}:
                    continue
                lines.append(
                    f"\n[Modal / Secondary Window] title={top_title!r} class={top_cls!r} "
                    f"handle={hex(top_h)} rect={top_rect}"
                )
                lines.extend(_collect_visible_controls(top_w, top_rect))
    except Exception as exc:
        lines.append(f"[Window enumeration error: {exc}]")

    lines.extend(
        [
            "",
            "--------------------------------------------------------------------------------",
            f"4. FULL UIA CONTROL TREE (print_control_identifiers, depth={tree_depth})",
            "--------------------------------------------------------------------------------",
        ]
    )
    buf = io.StringIO()
    try:
        with redirect_stdout(buf):
            uia_main.print_control_identifiers(depth=tree_depth)
        tree_out = buf.getvalue().strip()
        lines.append(tree_out or "(Empty UIA control tree)")
    except Exception as exc:
        lines.append(f"(print_control_identifiers failed: {exc})")

    output_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return output_path


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Inspect the open CarsPlus window using pywinauto (UIA backend) and dump to carsplus_ui_map.txt."
    )
    parser.add_argument(
        "--title-re",
        default=DEFAULT_TITLE_RE,
        help=f"Regex matching the CarsPlus window title (default: {DEFAULT_TITLE_RE!r}).",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_OUTPUT,
        help=f"Output file path (default: {DEFAULT_OUTPUT}).",
    )
    parser.add_argument(
        "--depth",
        type=int,
        default=None,
        help="Optional max depth for print_control_identifiers (default: full tree).",
    )
    args = parser.parse_args(argv)
    out = inspect_carsplus(title_re=args.title_re, output_path=args.output, tree_depth=args.depth)
    print(f"Wrote CarsPlus UIA inspection map to: {out.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
