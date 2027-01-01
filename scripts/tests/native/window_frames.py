"""Bounded client-DC traces for the private desktop synthetic Excel runner."""

import ctypes
import hashlib
from ctypes import wintypes
import time

from isolated_excel_ui import require


class _GuiThreadInfo(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.DWORD), ("flags", wintypes.DWORD),
        ("active", wintypes.HWND), ("focus", wintypes.HWND), ("capture", wintypes.HWND),
        ("menu", wintypes.HWND), ("moveSize", wintypes.HWND), ("caret", wintypes.HWND),
        ("caretRect", wintypes.RECT),
    ]


def _thread_context(owner, hwnd, thread):
    user = owner.windows.user
    get_dpi = user.GetDpiForWindow
    get_dpi.argtypes, get_dpi.restype = [wintypes.HWND], wintypes.UINT
    dpi = get_dpi(hwnd)
    require(dpi, "frame_dpi_unavailable")
    get_info = user.GetGUIThreadInfo
    get_info.argtypes = [wintypes.DWORD, ctypes.POINTER(_GuiThreadInfo)]
    get_info.restype = wintypes.BOOL
    info = _GuiThreadInfo()
    info.cbSize = ctypes.sizeof(info)
    if not get_info(thread, ctypes.byref(info)):
        raise ctypes.WinError(ctypes.get_last_error())
    return {"dpi": dpi, "focus": info.focus if info.focus and owner.matches(info.focus) else None}


def _target(owner, hwnd):
    api = owner.windows
    require(api.own_thread_desktop() == owner.desktop, "frame_worker_desktop_changed")
    owner.assert_window(hwnd)
    require(api.gui.IsWindowVisible(hwnd), "frame_window_hidden")
    thread, pid = api.process.GetWindowThreadProcessId(hwnd)
    require(thread and pid == owner.pid, "frame_thread_unconfirmed")
    _, _, width, height = api.gui.GetClientRect(hwnd)
    require(0 < width <= 3840 and 0 < height <= 2160, "frame_size_out_of_bounds")
    return thread, api.gui.GetClassName(hwnd), width, height


def _visual(path, frame):
    width, height = frame["width"], frame["height"]
    # Top-down 32-bit BI_RGB from capture_control. The fourth byte is reserved.
    with path.open("rb") as stream:
        stream.seek(54)
        pixels = stream.read(width * height * 4 + 1)
    require(len(pixels) == width * height * 4, "frame_read_incomplete")
    digest = hashlib.sha256()
    uniform = True
    for i in range(3):
        channel = pixels[i::4]
        digest.update(channel)
        uniform &= channel.count(channel[0]) == width * height
    return {"blank": uniform, "rgbSha256": digest.hexdigest()}


def _frame(owner, hwnd, identity, path, start):
    require(_target(owner, hwnd) == identity, "frame_target_changed")
    thread, kind, width, height = identity
    gui = owner.windows.gui
    context = _thread_context(owner, hwnd, thread)
    origin = gui.ClientToScreen(hwnd, (0, 0))
    # Hit testing is only a witness at five points. Window DCs can omit occluded pixels.
    hits = []
    for point in ((0, 0), (width - 1, 0), (width // 2, height // 2),
                  (0, height - 1), (width - 1, height - 1)):
        hit = gui.WindowFromPoint(gui.ClientToScreen(hwnd, point))
        hits.append(hit == hwnd or bool(hit and gui.IsChild(hwnd, hit)))

    def render(target, dc):
        # Like WindowCapture.cs, refresh the viewport before requesting full content.
        draw = owner.windows.user.PrintWindow
        draw.argtypes = [wintypes.HWND, wintypes.HDC, wintypes.UINT]
        draw.restype = wintypes.BOOL
        for flags in (1, 3):  # PW_CLIENTONLY, then also PW_RENDERFULLCONTENT
            require(target == hwnd and _target(owner, target) == identity, "frame_target_changed")
            require(draw(target, dc, flags), "frame_render_failed")

    began = time.monotonic()
    if kind in ("XLMAIN", "EXCEL7"):
        frame = owner.capture_control(hwnd, path, max_size=(width, height), draw=render)
        frame["source"] = "printWindowClient"
    else:
        frame = owner.capture_control(hwnd, path, max_size=(width, height))
        frame["source"] = "windowClientDC"
    end = time.monotonic()
    require(_target(owner, hwnd) == identity and (frame["width"], frame["height"]) == (width, height)
            and gui.ClientToScreen(hwnd, (0, 0)) == origin, "frame_target_changed")
    return {**frame, **context, **_visual(path, frame), "file": path.name, "hwnd": hwnd,
            "class": kind, "clientOrigin": origin,
            "clientHitsOfFive": sum(hits), "captureMs": round((end - began) * 1000, 2),
            "completedMs": round((end - start) * 1000, 2) if start is not None else None}


def _summary(frames):
    hashes = [frame["rgbSha256"] for frame in frames]
    changes = [i for i in range(1, len(frames)) if hashes[i] != hashes[i - 1]]
    return {
        "firstDifferentMs": frames[changes[0]]["completedMs"] if changes else None,
        "distinctFrames": len(set(hashes)), "blankFrames": sum(frame["blank"] for frame in frames),
        "lastChangeMs": frames[changes[-1]]["completedMs"] if changes else None,
        "singleFrameReversions": sum(a == c and a != b for a, b, c in zip(hashes, hashes[1:], hashes[2:])),
    }


def observe_transition(owner, targets, directory, action, *, confirm=None, seconds=0.45, period=0.05):
    """Call a short, addressed action once. Time samples from dispatch, including action overhead.

    Sequential snapshots cannot establish physical input, causality, readiness or absence of flicker.
    The caller independently verifies the workbook and action outcome.
    """
    require(0.1 <= seconds <= 2 and 0.01 <= period <= 0.25, "frame_budget_out_of_bounds")
    require(1 <= len(targets) <= 2 and targets.keys() <= {"panel", "excel"}
            and len(set(targets.values())) == len(targets), "frame_targets_invalid")
    targets = dict(targets)
    identities = {name: _target(owner, hwnd) for name, hwnd in targets.items()}
    row_bytes = sum(54 + width * height * 4 for _, _, width, height in identities.values())
    reserved = 3 if confirm is not None else 2
    limit = min(8, (256 * 1024 * 1024) // row_bytes - reserved)
    require(limit >= 1, "frame_storage_exceeded")
    directory.mkdir()

    def capture(index, start=None):
        return {name: _frame(owner, hwnd, identities[name], directory / f"{index:02}-{name}.bmp", start)
                for name, hwnd in targets.items()}

    before = capture(0)
    for name, hwnd in targets.items():
        require(_target(owner, hwnd) == identities[name], "frame_target_changed")
    start = time.monotonic()
    action()
    dispatched = time.monotonic()
    samples = []
    deadline = start + seconds
    while len(samples) < limit and time.monotonic() < deadline:
        samples.append(capture(len(samples) + 1, start))
        time.sleep(max(0, min(period, deadline - time.monotonic())))
    time.sleep(max(0, deadline - time.monotonic()))
    confirmed = None
    rows = [before, *samples]
    if confirm is not None:
        confirm()
        confirmed = capture(len(rows), start)
        rows.append(confirmed)
        time.sleep(period)
    after = capture(len(rows), start)
    rows.append(after)
    summary = {name: _summary([row[name] for row in rows]) for name in targets}
    for name in targets:
        summary[name]["postOutcomeFramesMatch"] = (
            confirmed[name]["rgbSha256"] == after[name]["rgbSha256"] if confirmed is not None else None)
    return {
        "directory": directory.name, "processId": owner.pid, "startedAtUtcFileTime": str(owner.created),
        "dispatchMs": round((dispatched - start) * 1000, 2), "requestedMs": round(seconds * 1000),
        "contentVerified": False, "continuousObservation": False,
        "before": before, "samples": samples, "after": after,
        "confirmed": confirmed, "summary": summary,
    }
