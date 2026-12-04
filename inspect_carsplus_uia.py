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


def watch_carsplus(
    title_re: str = DEFAULT_TITLE_RE,
    output_path: Path = Path("carsplus_live_trace.txt"),
    interval: float = 0.5,
) -> Path:
    """Passively watch CarsPlus while the user works manually (ZERO clicks/keystrokes).

    Logs every newly opened MDI child form, modal popup (#32770), tab/control layout change,
    and focused control coordinate into ``output_path`` until Ctrl+C.
    """
    import ctypes
    from ctypes import wintypes
    import time
    from pywinauto import Application  # type: ignore[import-not-found]

    class GUITHREADINFO(ctypes.Structure):
        _fields_ = [
            ("cbSize", wintypes.DWORD),
            ("flags", wintypes.DWORD),
            ("hwndActive", wintypes.HWND),
            ("hwndFocus", wintypes.HWND),
            ("hwndCapture", wintypes.HWND),
            ("hwndMenuOwner", wintypes.HWND),
            ("hwndMoveSize", wintypes.HWND),
            ("hwndCaret", wintypes.HWND),
            ("rcCaret", wintypes.RECT),
        ]

    user32 = ctypes.windll.user32
    target_win = _find_carsplus_window(title_re)
    main_hwnd = int(target_win.handle)
    main_title = _safe_str(lambda: target_win.window_text())
    pid = int(target_win.process_id())
    tid = int(user32.GetWindowThreadProcessId(main_hwnd, None))

    win32_app = Application(backend="win32").connect(process=pid)
    win32_main = win32_app.window(handle=main_hwnd)

    def _get_text(h: int) -> str:
        if not h:
            return ""
        n = user32.GetWindowTextLengthW(h)
        if n <= 0:
            return ""
        buf = ctypes.create_unicode_buffer(n + 2)
        user32.GetWindowTextW(h, buf, n + 2)
        return buf.value.replace("\r", " ").replace("\n", " ").strip()[:100]

    def _get_cls(h: int) -> str:
        if not h:
            return ""
        buf = ctypes.create_unicode_buffer(128)
        user32.GetClassNameW(h, buf, 128)
        return buf.value

    def _get_rect(h: int) -> Optional[Tuple[int, int, int, int]]:
        rc = wintypes.RECT()
        if h and user32.GetWindowRect(h, ctypes.byref(rc)):
            return int(rc.left), int(rc.top), int(rc.right), int(rc.bottom)
        return None

    def _get_focus_hwnd() -> int:
        gti = GUITHREADINFO()
        gti.cbSize = ctypes.sizeof(GUITHREADINFO)
        if tid and user32.GetGUIThreadInfo(tid, ctypes.byref(gti)):
            return int(gti.hwndFocus or 0)
        return 0

    header = [
        "================================================================================",
        "CarsPlus LIVE UI Tree Trace (Read-Only Passive Watcher)",
        f"Started : {datetime.now().isoformat(timespec='seconds')}",
        f"Title   : {main_title}",
        f"PID     : {pid}  Handle: {hex(main_hwnd)}",
        "================================================================================",
        "",
    ]
    output_path.write_text("\n".join(header), encoding="utf-8")

    print(f"Watching CarsPlus LIVE (read-only, zero interference) -> {output_path.resolve()}", flush=True)
    print("Go ahead and enter your multi-vehicle pickup / PPSR / Alter Payment Status in CarsPlus.", flush=True)
    print("Press Ctrl+C in this window when finished to stop recording.\n", flush=True)

    seen_windows: set[Tuple[int, str]] = set()
    last_focus_sig: Optional[Tuple[int, str, str]] = None
    last_grid_sig: Optional[Tuple[int, ...]] = None

    def _append(block_lines: List[str]) -> None:
        with output_path.open("a", encoding="utf-8") as fh:
            fh.write("\n".join(block_lines) + "\n")

    try:
        while True:
            stamp = datetime.now().strftime("%H:%M:%S.%f")[:-5]
            current_windows: List[Tuple[str, Any, int, str, Optional[Tuple[int, int, int, int]]]] = []
            try:
                for top_w in win32_app.windows(visible_only=True):
                    top_h = int(top_w.handle)
                    top_cls = _safe_str(lambda: top_w.class_name())
                    top_title = _safe_str(lambda: top_w.window_text())
                    if top_cls.lower() in {"tooltips_class32", "ime", "msctfime ui"}:
                        continue
                    if top_h == main_hwnd:
                        for desc in win32_main.descendants():
                            try:
                                if _safe_str(lambda: desc.class_name()) == "ThunderRT6FormDC" and desc.is_visible():
                                    dh = int(desc.handle)
                                    dt = _safe_str(lambda: desc.window_text())
                                    current_windows.append(("MDI Child", desc, dh, dt, _safe_rect(desc)))
                            except Exception:
                                continue
                    else:
                        current_windows.append(("Modal/Popup", top_w, top_h, top_title, _safe_rect(top_w)))
            except Exception:
                pass

            # Snapshot any newly opened or title-changed window/popup
            active_keys: set[Tuple[int, str]] = set()
            for kind, wobj, wh, wtitle, wrect in current_windows:
                key = (wh, wtitle)
                active_keys.add(key)
                if key not in seen_windows:
                    seen_windows.add(key)
                    wcls = _safe_str(lambda: wobj.class_name())
                    summary = f"[{stamp}] OPENED {kind}: title={wtitle!r} cls={wcls!r} hwnd={hex(wh)} rect={wrect}"
                    print(summary, flush=True)
                    snap = [
                        "",
                        "--------------------------------------------------------------------------------",
                        summary,
                        "--------------------------------------------------------------------------------",
                    ]
                    snap.extend(_dump_fast_win32_tree(wobj, wrect, depth=0, max_depth=5))
                    snap.append("  -- Visible controls (sorted by y, x) --")
                    snap.extend(_collect_win32_controls(wobj, wrect))
                    _append(snap)

            # Detect tab switches (e.g. Collection Details -> Vehicle Details ApexGrid moving onscreen)
            grid_rects: List[int] = []
            for _kind, wobj, wh, wtitle, wrect in current_windows:
                if "pickup" in wtitle.lower():
                    try:
                        for desc in wobj.descendants():
                            if _safe_str(lambda: desc.class_name()) == "TG60.ApexGridOleDB32.20" and desc.is_visible():
                                r = _safe_rect(desc)
                                if r and wrect and r[0] >= wrect[0] - 10:
                                    grid_rects.extend([wh, r[0] - wrect[0], r[1] - wrect[1], r[2] - r[0], r[3] - r[1]])
                    except Exception:
                        pass
            grid_sig = tuple(grid_rects)
            if grid_sig and grid_sig != last_grid_sig:
                last_grid_sig = grid_sig
                msg = f"[{stamp}] PICKUPS VISIBLE APEXGRID(S) (hwnd, rel_x, rel_y, w, h): {grid_sig}"
                print(msg, flush=True)
                _append([msg])

            # Track focused control inside CarsPlus
            fh = _get_focus_hwnd()
            if fh:
                fcls = _get_cls(fh)
                ftxt = _get_text(fh)
                fsig = (fh, fcls, ftxt)
                if fsig != last_focus_sig:
                    last_focus_sig = fsig
                    frect = _get_rect(fh)
                    fcid = int(user32.GetDlgCtrlID(fh)) if fh else 0
                    # Find containing form rect for relative coordinates
                    form_title = main_title
                    form_rect = _get_rect(main_hwnd)
                    for _kind, _wobj, _wh, wt, wr in current_windows:
                        if wr and frect and wr[0] <= frect[0] <= wr[2] and wr[1] <= frect[1] <= wr[3]:
                            form_title = wt
                            form_rect = wr
                            break
                    rel_str = ""
                    if frect and form_rect:
                        rx, ry = frect[0] - form_rect[0], frect[1] - form_rect[1]
                        rw, rh = frect[2] - frect[0], frect[3] - frect[1]
                        rel_str = f"rel=(x={rx}, y={ry}, {rw}x{rh})"
                    msg = f"[{stamp}] FOCUS: form={form_title!r} cls={fcls!r} cid={fcid} {rel_str} text={ftxt!r}"
                    print(msg, flush=True)
                    _append([msg])

            # Prune closed windows from seen_windows so re-opening them logs cleanly
            seen_windows = {k for k in seen_windows if k in active_keys}
            time.sleep(max(0.15, interval))
    except KeyboardInterrupt:
        footer = f"\n[{datetime.now().strftime('%H:%M:%S')}] Stopped live watch by user (Ctrl+C)."
        _append([footer])
        print(f"\nStopped. Saved complete live UI trace to: {output_path.resolve()}", flush=True)

    return output_path


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Fast CarsPlus UI Tree inspector & live passive watcher (Win32 + bounded UIA)."
    )
    parser.add_argument(
        "--title-re",
        default=DEFAULT_TITLE_RE,
        help=f"Regex matching the CarsPlus window title (default: {DEFAULT_TITLE_RE!r}).",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="Output file path (default: carsplus_ui_map.txt, or carsplus_live_trace.txt with --watch).",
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
    parser.add_argument(
        "--watch",
        action="store_true",
        help="Continuously watch CarsPlus in read-only mode while you enter vehicles manually (stop with Ctrl+C).",
    )
    parser.add_argument(
        "--interval",
        type=float,
        default=0.5,
        help="Polling interval in seconds for --watch mode (default: 0.5).",
    )
    args = parser.parse_args(argv)
    if args.watch:
        out_path = args.output or Path("carsplus_live_trace.txt")
        watch_carsplus(title_re=args.title_re, output_path=out_path, interval=args.interval)
        return 0

    out_path = args.output or DEFAULT_OUTPUT
    out = inspect_carsplus(
        title_re=args.title_re,
        output_path=out_path,
        tree_depth=args.depth,
        include_uia_tree=not args.win32_only,
        max_uia_nodes=args.max_uia_nodes,
    )
    print(f"Wrote CarsPlus UI tree to: {out.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
