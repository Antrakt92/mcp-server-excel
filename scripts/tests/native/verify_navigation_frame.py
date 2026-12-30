"""Check an isolated navigation run's modeless VBA menu frame without opening Excel."""

import argparse
import hashlib
import json
from pathlib import Path
import struct

from isolated_excel_ui import require


def verify_frame(data, trace):
    frame = trace["controlFrame"]
    width, height = frame["width"], frame["height"]
    require(7 < width <= 800 and 10 < height <= 600, "invalid_menu_size")
    require(len(data) == 54 + width * height * 4, "incomplete_menu_frame")
    require(hashlib.sha256(data).hexdigest() == frame["sha256"], "menu_frame_hash_mismatch")
    # capture_control emits a top-down uncompressed 32-bit DIB.
    require(struct.unpack_from("<2sIHHIIiiHHI", data) ==
            (b"BM", len(data), 0, 0, 54, 40, width, -height, 1, 32, 0), "unexpected_menu_bitmap")
    # The final pointer movement enters MenuDestination. Compare its blue
    # background witness at (7, 10) with the independent window DC reading.
    offset = 54 + 4 * (10 * width + 7)
    blue, green, red = data[offset:offset + 3]
    require([red | green << 8 | blue << 16] == trace["last"] == [140 | 185 << 8 | 230 << 16],
            "menu_frame_hover_mismatch")
    # A solid blue rectangle would satisfy the background check alone.
    center = 54 + 4 * ((height // 3) * width + width // 2)
    require(data[center:center + 3] != data[offset:offset + 3], "menu_button_contrast_missing")


def verify_navigation(directory):
    report = json.loads((directory / "result.json").read_text(encoding="utf-8"))
    require(report["scenario"] == "navigation" and report["passed"] is True, "navigation_run_failed")
    actions = report["worker"]["observation"]["navigation"]["actions"]
    require(len(actions) == 4, "incomplete_navigation")
    trace = actions[0]["hoverTrace"]
    with (directory / "hover-control.bmp").open("rb") as stream:
        verify_frame(stream.read(54 + 800 * 600 * 4 + 1), trace)
    return {"menuWindow": actions[0]["menuWindow"], "frame": trace["controlFrame"],
            "calibrationSamples": trace["calibrationSamples"], "counts": trace["counts"]}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--directory", type=Path, required=True, help="Completed navigation output directory")
    print(json.dumps(verify_navigation(parser.parse_args().directory)))
