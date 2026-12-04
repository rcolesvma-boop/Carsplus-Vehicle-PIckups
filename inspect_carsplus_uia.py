#!/usr/bin/env python3
"""Fast CarsPlus v3.43.1 UI Tree & Inspector (Win32 + depth-capped UIA).

Captures:
  1. Top-level menus + complete VB6 Win32 menu hierarchy (with menu IDs)
  2. Active tab controls (SSTabCtlWndClass / SysTabControl32)
  3. All visible MDI child forms & modal dialogs with exact Win32 class,
     control_id, relative (x, y) coordinates, size, and text (fast <1s scan)
  4. Indented UI tree (fast depth-capped tree that avoids UIA ComboBox stalls)

Usage (Windows):
    .\\.venv\\Scripts\\python.exe inspect_carsplus_uia.py
    .\\.venv\\Scripts\\python.exe inspect_carsplus_uia.py --output carsplus_ui_map.txt
    .\\.venv\\Scripts\\python.exe inspect_carsplus_uia.py --depth 4
"""

from __future__ import annotations

import argparse
import re
import sys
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


def _format_win32_control_row(ctrl: Any, parent_rect: Optional[Tuple[int, int, int, int]]) -> Optional[Tuple[int, int, str]]:
    try:
        if not ctrl.is_visible():
            return None
        rect = _safe_rect(ctrl)
        if not rect:
            return None
        w = rect[2] - rect[0]
        h = rect[3] - rect[1]
        if w <= 0 or h <= 0:
            return None
        rel_x = rect[0] - parent_rect[0] if parent_rect else rect[0]
        rel_y = rect[1] - parent_rect[1] if parent_rect else rect[1]
        cls = _safe_str(lambda: ctrl.class_name())
        txt = _safe_str(lambda: ctrl.window_text()).replace("\r", " ").replace("\n", " ")[:70]
        cid = _safe_str(lambda: ctrl.control_id())
        en = _safe_str(lambda: ctrl.is_enabled(), "?")
        handle = int(getattr(ctrl, "handle", 0) or 0)
        line = (
            f"  (y={rel_y:4d}, x={rel_x:4d}, {w:4d}x{h:<3d}) "
            f"cls={cls!r:28s} cid={cid:6s} en={en:5s} hwnd={hex(handle):10s} text={txt!r}"
        )
        return rel_y, rel_x, line
    except Exception:
        return None


def _collect_win32_controls(container: Any, container_rect: Optional[Tuple[int, int, int, int]]) -> List[str]:
    rows: List[Tuple[int, int, str]] = []
    try:
        for ctrl in container.descendants():
            row = _format_win32_control_row(ctrl, container_rect)
            if row is not None:
                rows.append(row)
    except Exception as exc:
        return [f"  [Win32 control scan note: {exc}]"]
    rows.sort(key=lambda item: (item[0], item[1]))
    return [line for _, _, line in rows] or ["  (No visible child controls found.)"]


def _dump_fast_win32_tree(
    ctrl: Any,
    root_rect: Optional[Tuple[int, int, int, int]],
    depth: int = 0,
    max_depth: int = 6,
    prefix: str = "",
) -> List[str]:
    """Render a crisp ASCII UI tree using Win32 children() — finishes in milliseconds even on huge VB6 forms."""
    lines: List[str] = []
    try:
        children = [c for c in ctrl.children() if _safe_str(lambda: c.is_visible()) == "True"]
    except Exception:
        return lines

    for idx, ch in enumerate(children):
        is_last = idx == len(children) - 1
        branch = "└── " if is_last else "├── "
        cls = _safe_str(lambda: ch.class_name())
        txt = _safe_str(lambda: ch.window_text()).replace("\r", " ").replace("\n", " ")[:60]
        cid = _safe_str(lambda: ch.control_id())
        rect = _safe_rect(ch)
        pos_str = ""
        if rect:
            w, h = rect[2] - rect[0], rect[3] - rect[1]
            rx = rect[0] - root_rect[0] if root_rect else rect[0]
            ry = rect[1] - root_rect[1] if root_rect else rect[1]
            pos_str = f" [x={rx}, y={ry}, {w}x{h}]"
        label = f"{cls}"
        if txt:
            label += f" '{txt}'"
        if cid and cid != "0":
            label += f" (cid={cid})"
        lines.append(f"{prefix}{branch}{label}{pos_str}")

        if depth + 1 < max_depth and cls not in {"ComboBox", "ListBox", "ScrollBar"}:
            next_prefix = prefix + ("    " if is_last else "│   ")
            # For MDI child forms, display inner coordinates relative to that child form
            child_root_rect = rect if cls == "ThunderRT6FormDC" else root_rect
            lines.extend(_dump_fast_win32_tree(ch, child_root_rect, depth + 1, max_depth, next_prefix))
    return lines


def _dump_fast_uia_tree(
    ctrl: Any,
    depth: int = 0,
    max_depth: int = 4,
    prefix: str = "",
    max_nodes: int = 350,
    counter: Optional[List[int]] = None,
) -> List[str]:
    """Render a bounded UIA tree, skipping ComboBox/List internals that stall 64->32-bit VB6 bridges."""
    if counter is None:
        counter = [0]
    lines: List[str] = []
    if depth >= max_depth or counter[0] >= max_nodes:
        return lines

    try:
        children = ctrl.children()
    except Exception:
        return lines

    skip_descend_types = {"ComboBox", "List", "ScrollBar", "MenuBar", "StatusBar"}
    for idx, ch in enumerate(children):
        if counter[0] >= max_nodes:
            lines.append(f"{prefix}└── ... (truncated at {max_nodes} UIA nodes; pass --max-uia-nodes to raise)")
            break
        counter[0] += 1
        is_last = idx == len(children) - 1
        branch = "└── " if is_last else "├── "
        ctype = _safe_str(lambda: ch.element_info.control_type)
        name = _safe_str(lambda: ch.window_text()).replace("\r", " ").replace("\n", " ")[:60]
        cls = _safe_str(lambda: ch.element_info.class_name)
        auto_id = _safe_str(lambda: ch.element_info.automation_id)
        rect = _safe_rect(ch)
        meta_parts: List[str] = []
        if cls:
            meta_parts.append(f"cls={cls}")
        if auto_id:
            meta_parts.append(f"id={auto_id}")
        if rect:
            meta_parts.append(f"rect={rect}")
        meta = f" ({', '.join(meta_parts)})" if meta_parts else ""
        lines.append(f"{prefix}{branch}[{ctype}] {name!r}{meta}")

        if ctype not in skip_descend_types and depth + 1 < max_depth:
            next_prefix = prefix + ("    " if is_last else "│   ")
            lines.extend(_dump_fast_uia_tree(ch, depth + 1, max_depth, next_prefix, max_nodes, counter))
    return lines


def _find_carsplus_window(title_re: str) -> Any:
    from pywinauto import Desktop  # type: ignore[import-not-found]

    pattern = re.compile(title_re, re.IGNORECASE)
    for win in Desktop(backend="win32").windows(visible_only=True):
        title = _safe_str(lambda: win.window_text())
        if title and pattern.search(title):
            return win
    raise RuntimeError(
        f"No visible CarsPlus window matched title regex {title_re!r}. "
        "Please make sure CarsPlus is open and logged in, then re-run."
    )


def inspect_carsplus(
    title_re: str = DEFAULT_TITLE_RE,
    output_path: Path = DEFAULT_OUTPUT,
    tree_depth: int = 4,
    include_uia_tree: bool = True,
    max_uia_nodes: int = 350,
) -> Path:
    from pywinauto import Application  # type: ignore[import-not-found]

    print("[1/4] Connecting to CarsPlus...", flush=True)
    target_win = _find_carsplus_window(title_re)
    hwnd = int(target_win.handle)
    title = _safe_str(lambda: target_win.window_text())
    pid = int(target_win.process_id())

    try:
        if target_win.is_minimized():
            target_win.restore()
    except Exception:
        pass

    win32_app = Application(backend="win32").connect(process=pid)
    win32_main = win32_app.window(handle=hwnd)
    main_rect = _safe_rect(win32_main)

    lines: List[str] = [
        "================================================================================",
        "CarsPlus UI Tree & Inspection Map (Fast Win32 + Bounded UIA)",
        f"Timestamp : {datetime.now().isoformat(timespec='seconds')}",
        f"Title     : {title}",
        f"Handle    : {hex(hwnd)}",
        f"PID       : {pid}",
        f"Class     : {_safe_str(lambda: win32_main.class_name())}",
        f"Rect      : {main_rect}",
        "================================================================================",
        "",
        "--------------------------------------------------------------------------------",
        "1. FULL MENU HIERARCHY (Win32 classic VB6 menu)",
        "--------------------------------------------------------------------------------",
    ]

    print("[2/4] Reading menu hierarchy & active MDI child forms...", flush=True)
    try:
        menu = win32_main.menu()
        if menu is not None:
            lines.extend(_dump_win32_menu_tree(menu.items()))
        else:
            lines.append("(No classic Win32 menu attached.)")
    except Exception as exc:
        lines.append(f"(Win32 menu read failed: {exc})")

    lines.extend(
        [
            "",
            "--------------------------------------------------------------------------------",
            "2. FAST WIN32 UI TREE (Active Windows & Controls)",
            "--------------------------------------------------------------------------------",
            f"{_safe_str(lambda: win32_main.class_name())} '{title}' [rect={main_rect}]",
        ]
    )
    lines.extend(_dump_fast_win32_tree(win32_main, main_rect, depth=0, max_depth=6))

    lines.extend(
        [
            "",
            "--------------------------------------------------------------------------------",
            "3. VISIBLE MDI CHILD FORMS, TABS & MODAL DIALOGS (sorted by y, x)",
            "--------------------------------------------------------------------------------",
        ]
    )
    try:
        for top_w in win32_app.windows(visible_only=True):
            top_h = int(top_w.handle)
            top_title = _safe_str(lambda: top_w.window_text())
            top_cls = _safe_str(lambda: top_w.class_name())
            top_rect = _safe_rect(top_w)
            if top_h == hwnd:
                mdi_children = []
                for desc in win32_main.descendants():
                    try:
                        if _safe_str(lambda: desc.class_name()) == "ThunderRT6FormDC" and desc.is_visible():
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
                        lines.extend(_collect_win32_controls(ch, ch_rect))
                else:
                    lines.append(f"\n[Main Window Controls] title={top_title!r} class={top_cls!r} rect={top_rect}")
                    lines.extend(_collect_win32_controls(win32_main, top_rect))
            else:
                if top_cls.lower() in {"tooltips_class32", "ime", "msctfime ui"}:
                    continue
                lines.append(
                    f"\n[Modal / Secondary Window] title={top_title!r} class={top_cls!r} "
                    f"handle={hex(top_h)} rect={top_rect}"
                )
                lines.extend(_collect_win32_controls(top_w, top_rect))
    except Exception as exc:
        lines.append(f"[Window enumeration error: {exc}]")

    if include_uia_tree:
        print(f"[3/4] Reading bounded UIA tree (depth={tree_depth}, max={max_uia_nodes} nodes)...", flush=True)
        lines.extend(
            [
                "",
                "--------------------------------------------------------------------------------",
                f"4. BOUNDED UIA CONTROL TREE (depth={tree_depth}, max_nodes={max_uia_nodes})",
                "--------------------------------------------------------------------------------",
            ]
        )
        try:
            uia_app = Application(backend="uia").connect(process=pid)
            uia_main = uia_app.window(handle=hwnd)
            lines.append(f"[Window] {title!r} (cls={_safe_str(lambda: uia_main.element_info.class_name)})")
            lines.extend(_dump_fast_uia_tree(uia_main, depth=0, max_depth=tree_depth, max_nodes=max_uia_nodes))
        except Exception as exc:
            lines.append(f"(Bounded UIA scan skipped: {exc})")
    else:
        print("[3/4] Skipping UIA tree (--win32-only).", flush=True)

    print(f"[4/4] Writing UI tree to {output_path}...", flush=True)
    output_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return output_path


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Fast CarsPlus UI Tree inspector (Win32 + bounded UIA) -> carsplus_ui_map.txt."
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
        default=4,
        help="Max depth for bounded UIA tree (default: 4).",
    )
    parser.add_argument(
        "--max-uia-nodes",
        type=int,
        default=350,
        help="Max UIA nodes to visit so ComboBox lists cannot stall the scan (default: 350).",
    )
    parser.add_argument(
        "--win32-only",
        action="store_true",
        help="Skip UIA scan completely for instant (<1s) Win32 tree output.",
    )
    args = parser.parse_args(argv)
    out = inspect_carsplus(
        title_re=args.title_re,
        output_path=args.output,
        tree_depth=args.depth,
        include_uia_tree=not args.win32_only,
        max_uia_nodes=args.max_uia_nodes,
    )
    print(f"Wrote CarsPlus UI tree to: {out.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
