"""Build assets/demo.gif: a terminal run of the CLI on the synthetic LBO model,
followed by the HTML report it writes. Needs Pillow and Chrome/Chromium (for the report shot).

Usage: python assets/make_demo_gif.py
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import tempfile

from PIL import Image, ImageDraw, ImageFont

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "assets", "demo.gif")
W, H = 1560, 780
BG = (24, 26, 33)
BAR = (40, 43, 54)
FG = (222, 226, 235)
DIM = (130, 138, 155)
SEV = {"CRITICAL": (255, 95, 95), "HIGH": (255, 140, 90), "MEDIUM": (240, 200, 80), "LOW": (90, 200, 230), "INFO": DIM}
FONT_PATHS = [
    "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationMono-Regular.ttf",
]
BOLD_PATHS = [
    "/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationMono-Bold.ttf",
]


def font(paths, size):
    for p in paths:
        if os.path.exists(p):
            return ImageFont.truetype(p, size)
    return ImageFont.load_default()


MONO = font(FONT_PATHS, 19)
BOLD = font(BOLD_PATHS, 19)
LINE_H = 27
LEFT = 26
TOP = 62


def run_cli_clean_copy() -> list[str]:
    tmp = tempfile.mkdtemp()
    shutil.copytree(os.path.join(ROOT, "examples"), os.path.join(tmp, "examples"))
    env = dict(os.environ, PYTHONPATH=os.path.join(ROOT, "src"), FORCE_COLOR="1")
    r = subprocess.run([sys.executable, "-m", "deal_model_audit", "examples/lbo_with_errors.xlsx", "-o", "lbo-audit"],
                       cwd=tmp, env=env, capture_output=True, text=True)
    shutil.rmtree(tmp)
    return r.stdout.rstrip("\n").split("\n")


ANSI = re.compile(r"\033\[([0-9;]*)m")


def segments(line: str):
    out = []
    color = FG
    bold = False
    pos = 0
    for m in ANSI.finditer(line):
        if m.start() > pos:
            out.append((line[pos:m.start()], color, bold))
        code = m.group(1)
        if code in ("", "0"):
            color, bold = FG, False
        elif code in ("31", "1;31"):
            color, bold = SEV["CRITICAL"], code == "1;31"
        elif code == "33":
            color = SEV["MEDIUM"]
        elif code == "36":
            color = SEV["LOW"]
        elif code == "90":
            color = DIM
        pos = m.end()
    if pos < len(line):
        out.append((line[pos:], color, bold))
    return out


def window(title="deal-model-audit"):
    img = Image.new("RGB", (W, H), BG)
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, W, 40], fill=BAR)
    for i, c in enumerate([(255, 95, 86), (255, 189, 46), (39, 201, 63)]):
        d.ellipse([18 + i * 24, 13, 32 + i * 24, 27], fill=c)
    d.text((W // 2, 20), title, font=font(FONT_PATHS, 16), fill=DIM, anchor="mm")
    return img, d


def draw_lines(d, lines, start_row=0):
    for i, line in enumerate(lines):
        x = LEFT
        y = TOP + (i + start_row) * LINE_H
        for text, color, bold in segments(line):
            f = BOLD if bold else MONO
            d.text((x, y), text, font=f, fill=color)
            x += d.textlength(text, font=f)


PROMPT = "\033[32m$\033[0m "


def main():
    frames: list[Image.Image] = []
    durations: list[int] = []
    cmd = "deal-model-audit examples/lbo_with_errors.xlsx -o lbo-audit"

    def add(img, ms):
        frames.append(img)
        durations.append(ms)

    # typing
    for n in range(0, len(cmd) + 1, 2):
        img, d = window()
        draw_lines(d, [PROMPT + cmd[:n] + ("\u2588" if n < len(cmd) else "")])
        add(img, 45)
    img, d = window()
    draw_lines(d, [PROMPT + cmd])
    add(img, 500)

    out = run_cli_clean_copy()
    shown: list[str] = [PROMPT + cmd]
    for line in out:
        shown.append(line)
        img, d = window()
        draw_lines(d, shown)
        add(img, 260 if line.strip() else 120)
    add(frames[-1], 2200)

    # HTML report screenshot
    chrome = shutil.which("google-chrome") or shutil.which("chromium") or shutil.which("chromium-browser")
    report = os.path.join(ROOT, "examples", "reports", "lbo_with_errors-audit.html")
    if chrome and os.path.exists(report):
        shot = os.path.join(tempfile.mkdtemp(), "report.png")
        subprocess.run([chrome, "--headless=new", "--no-sandbox", "--disable-gpu", "--hide-scrollbars",
                        f"--window-size={W},{H}", f"--screenshot={shot}", "file://" + report],
                       capture_output=True)
        if os.path.exists(shot):
            rep = Image.open(shot).convert("RGB").resize((W, H))
            add(rep, 4500)

    pal = [f.convert("P", palette=Image.ADAPTIVE, colors=128) for f in frames]
    pal[0].save(OUT, save_all=True, append_images=pal[1:], duration=durations, loop=0, optimize=True)
    print(f"wrote {OUT}: {len(frames)} frames, {os.path.getsize(OUT) / 1024:.0f} KB")


if __name__ == "__main__":
    main()
