"""Render the fork's landing-page demo with Pillow, FFmpeg and Windows fonts."""

import argparse
from functools import lru_cache
import math
import os
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory

from PIL import Image, ImageDraw, ImageFont, ImageOps


ROOT = Path(__file__).resolve().parents[2]
LANDING = ROOT / "docs/fork/landing"
SIZE = (1280, 720)
FPS = 30
FONT_DIR = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"
INK = "#eef9f4"
MUTED = "#b3c9c0"
MINT = "#9af2cb"
AMBER = "#ffd087"
SURFACE = "#172b28"
BORDER = "#38574e"

# Each caption describes a visible result or an action from the saved test receipt.
CAPTIONS = (
    (0, 5, "Excel MCP connects your assistant\nto Microsoft Excel on Windows."),
    (5, 9, "The workbook was opened read-only.\nExcel MCP refused a write."),
    (9, 13, "After closing the audit session,\nthe saved workbook's SHA-256 matched."),
    (13, 17, "The edit used the VBA module's\nlast-read source hash."),
    (17, 21, "Reading the module back confirmed\nthe change from Draft to Reviewed."),
    (21, 25, "The saved VBA project changed,\nas expected."),
    (25, 30, "Excel also changed document properties.\nThat part was outside the allowlist."),
    (30, 35, "Try a read-only audit on a test workbook.\nUse the Windows quick start."),
)
DURATION = CAPTIONS[-1][1]


@lru_cache(maxsize=32)
def font(size, face="segoeui"):
    return ImageFont.truetype(str(FONT_DIR / (face + ".ttf")), size)


def label(draw, point, text, size, color=INK, face="segoeui"):
    draw.text(point, text, fill=color, font=font(size, face), anchor="lt")


def headline(draw, point, text, size=61):
    label(draw, point, text, size, face="segoeuib")


def panel(draw, box, fill=SURFACE, outline=BORDER, radius=20):
    draw.rounded_rectangle(box, radius=radius, fill=fill, outline=outline, width=1)


def pill(draw, x, y, text, foreground=MINT, background="#254239"):
    typeface = font(22, "segoeuib")
    width = math.ceil(typeface.getlength(text)) + 36
    panel(draw, (x, y, x + width, y + 42), background, background, 14)
    label(draw, (x + 18, y + 9), text, 22, foreground, "segoeuib")


def create_backdrop():
    image = Image.new("RGB", SIZE, "#0b1517")
    draw = ImageDraw.Draw(image)
    for y in range(SIZE[1]):
        amount = (1 - y / SIZE[1]) ** 2
        draw.line((0, y, SIZE[0], y), fill=(11 + int(10 * amount), 21 + int(26 * amount), 23 + int(22 * amount)))
    for x in range(768, SIZE[0], 48):
        draw.line((x, 0, x, 139), fill="#27423a")
    for y in range(18, 139, 38):
        draw.line((768, y, SIZE[0], y), fill="#27423a")
    return image


BACKDROP = create_backdrop()
ICON = Image.open(LANDING / "icon.png").convert("RGBA").resize((38, 38), Image.Resampling.LANCZOS)
EXCEL = Image.open(ROOT / "videos/excel-mcp-intro/assets/excel-demo-table-chart.png").convert("RGB")
CROP = EXCEL.crop((10, 10, 1360, 800))


def ease(seconds, span):
    return 1 - (1 - min(1, max(0, seconds / span))) ** 3


def excel_example(image, draw, elapsed):
    panel(draw, (585, 168, 1214, 560), "#152623")
    zoom = ease(elapsed, 4)
    screenshot = ImageOps.fit(
        CROP.crop((int(56 * zoom), 0, 1350, 790)),
        (607, 344),
        method=Image.Resampling.BICUBIC,
    )
    image.paste(screenshot, (596, 180))
    label(draw, (605, 535), "Desktop Excel · example workbook", 20, MUTED)


def result(draw, x, elapsed, text, note, color=MINT):
    offset = round(20 * (1 - ease(elapsed, 0.48)))
    panel(draw, (x, 362 + offset, x + 554, 540 + offset))
    label(draw, (x + 26, 394 + offset), text, 48, color, "segoeuib")
    label(draw, (x + 27, 473 + offset), note, 25, MUTED)


def frame(time):
    image = BACKDROP.copy()
    draw = ImageDraw.Draw(image)
    image.paste(ICON, (66, 47), ICON)
    label(draw, (118, 49), "Excel MCP", 24, face="segoeuib")
    label(draw, (118, 77), "Antrakt Fork", 17, MUTED)
    draw.line((66, 111, 1214, 111), fill=BORDER)

    if time < 5:
        excel_example(image, draw, time)
        headline(draw, (66, 172), "Give your AI", 66)
        headline(draw, (66, 250), "real Excel.", 72)
        label(draw, (68, 362), "Open, edit and verify workbooks", 32, MUTED)
        label(draw, (68, 406), "in desktop Microsoft Excel.", 32, MUTED)
        pill(draw, 68, 494, "Windows · MCP and CLI")
        footer = "Excel workbook audit"
    elif time < 13:
        pill(draw, 66, 151, "Read-only")
        headline(draw, (66, 224), "Start with an audit")
        label(draw, (68, 306), "Open an XLSM in read-only mode and inspect its contents.", 29, MUTED)
        result(draw, 66, time - 5, "Write refused", "Excel MCP returned Permissions.")
        if time >= 9:
            result(draw, 660, time - 9, "Hash matched", "The saved workbook was unchanged.")
        footer = "Synthetic XLSM · Excel MCP 5.13.0"
    elif time < 21:
        pill(draw, 66, 151, "VBA editing")
        headline(draw, (66, 224), "Edit VBA with a guard")
        label(draw, (68, 306), "Pass the last-read source hash when replacing the module.", 29, MUTED)
        result(draw, 66, time - 13, "Draft", "AuditDemo · before the edit", INK)
        if time >= 17:
            result(draw, 660, time - 17, "Reviewed", "AuditDemo · confirmed by readback")
        footer = "Synthetic XLSM · Excel MCP 5.13.0"
    elif time < 30:
        pill(draw, 66, 151, "Saved-file comparison")
        headline(draw, (66, 224), "See what the save changed")
        panel(draw, (66, 320, 1214, 552))
        label(draw, (94, 352), "xl/vbaProject.bin", 32, face="consola")
        pill(draw, 925, 344, "On the allowlist")
        if time >= 25:
            offset = round(16 * (1 - ease(time - 25, 0.48)))
            panel(draw, (81, 423 + offset, 1199, 534 + offset), "#30332a", "#514730", 13)
            label(draw, (94, 461 + offset), "docProps/core.xml", 32, face="consola")
            pill(draw, 925, 449 + offset, "Outside the list", AMBER, "#49381f")
        footer = "Synthetic XLSM · Excel MCP 5.13.0"
    else:
        headline(draw, (66, 212), "Try your first")
        headline(draw, (66, 284), "read-only audit.", 76)
        label(draw, (70, 400), "Start with a closed test workbook.", 30, MUTED)
        label(draw, (70, 488), "Windows quick start", 24, MUTED, "segoeuib")
        label(draw, (70, 542), "excelmcp-antrakt.vercel.app/quickstart/", 27, MINT, "consola")
        footer = "Excel MCP · open source on GitHub"

    label(draw, (67, 598), footer, 19, MUTED)
    draw.rounded_rectangle((66, 638, 1214, 643), radius=2, fill=BORDER)
    endpoint = 66 + int(1148 * time / DURATION)
    draw.line((66, 640, endpoint, 640), fill=MINT, width=3)
    return image


def timestamp(seconds):
    return f"00:{seconds // 60:02d}:{seconds % 60:02d}.000"


def render(destination):
    destination.mkdir(parents=True, exist_ok=True)
    frame(0.7).save(destination / "demo-poster.png", optimize=True)
    captions = ["WEBVTT\n"]
    for start, end, text in CAPTIONS:
        captions.append(f"{timestamp(start)} --> {timestamp(end)}\n{text}\n")
    (destination / "audit-demo.vtt").write_text("\n".join(captions), encoding="utf-8")

    # Render a single frame stream. Compose cuts without stretching the screenshots.
    with TemporaryDirectory() as temp_dir:
        movie = Path(temp_dir) / "audit-demo.mp4"
        command = [
            "ffmpeg", "-hide_banner", "-loglevel", "error", "-f", "rawvideo", "-pixel_format", "rgb24",
            "-video_size", f"{SIZE[0]}x{SIZE[1]}", "-framerate", str(FPS), "-i", "-",
            "-c:v", "libx264", "-crf", "21", "-preset", "medium", "-pix_fmt", "yuv420p",
            "-movflags", "+faststart", str(movie),
        ]
        with subprocess.Popen(command, stdin=subprocess.PIPE) as encoder:
            for index in range(DURATION * FPS):
                time = index / FPS
                shot = frame(time)
                for cut in (5, 9, 13, 17, 21, 25, 30):
                    if cut <= time < cut + 0.26:
                        shot = Image.blend(frame(cut - 1 / FPS), shot, ease(time - cut, 0.26))
                        break
                encoder.stdin.write(shot.tobytes())
            encoder.stdin.close()
            if encoder.wait() != 0:
                raise RuntimeError("FFmpeg could not encode audit-demo.mp4")
        (destination / movie.name).write_bytes(movie.read_bytes())


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, default=LANDING, help="directory for the MP4, PNG and WebVTT")
    render(parser.parse_args().out)
