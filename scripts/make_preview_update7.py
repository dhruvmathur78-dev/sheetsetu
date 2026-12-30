"""Rendered preview for Update 7 (phone flow fix) — NOT a live screenshot.

Numbers come from the real sample pipeline (52 rows, Auto-Clean 52->48).
Shows the two phone screens that changed: Step 1 sample button, and the
auto-landing on Step 2 with the big next-step button.
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from PIL import Image, ImageDraw, ImageFont

from sheetsetu.quality import clean_dataframe, quality_report
from sheetsetu.templates import sample_dirty_sales

TEAL = (15, 118, 110)
DARK = (19, 78, 74)
INDIGO = (55, 48, 163)
CORAL = (255, 107, 74)
BG = (240, 253, 250)
CARD = (255, 255, 255)
MUTED = (71, 85, 105)
BORDER = (204, 251, 241)
GREEN_BG = (220, 252, 231)
FONT_DIR = "/usr/share/fonts/truetype/dejavu"


def font(size: int, bold: bool = False):
    name = "DejaVuSans-Bold.ttf" if bold else "DejaVuSans.ttf"
    return ImageFont.truetype(f"{FONT_DIR}/{name}", size)


def wrap(draw, text, fnt, max_w):
    words, lines, cur = text.split(), [], ""
    for w in words:
        trial = f"{cur} {w}".strip()
        if draw.textlength(trial, font=fnt) <= max_w:
            cur = trial
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines


def phone(draw, x, y, w, h, title):
    draw.rounded_rectangle([x, y, x + w, y + h], 36, fill=CARD,
                           outline=(148, 163, 184), width=3)
    draw.rounded_rectangle([x + 14, y + 14, x + w - 14, y + 128], 20, fill=TEAL)
    draw.text((x + 34, y + 30), "SheetSetu", font=font(30, True), fill=(255, 255, 255))
    draw.text((x + 34, y + 74), "Raw Excel do, ready report lo.",
              font=font(19, True), fill=(253, 186, 155))
    draw.text((x + 30, y + 146), title, font=font(17), fill=MUTED)
    return y + 182


def button(draw, x, y, w, label, primary=True):
    fill = CORAL if primary else CARD
    draw.rounded_rectangle([x, y, x + w, y + 58], 29, fill=fill,
                           outline=None if primary else TEAL, width=2)
    fnt = font(20, True)
    tw = draw.textlength(label, font=fnt)
    draw.text((x + (w - tw) / 2, y + 15), label, font=fnt,
              fill=(255, 255, 255) if primary else TEAL)
    return y + 74


def card(draw, x, y, w, heading, body):
    lines = wrap(draw, body, font(18), w - 44)
    h = 52 + 26 * len(lines)
    draw.rounded_rectangle([x, y, x + w, y + h], 16, fill=CARD, outline=BORDER, width=2)
    draw.rectangle([x, y + 8, x + 6, y + h - 8], fill=CORAL)
    draw.text((x + 22, y + 14), heading, font=font(20, True), fill=DARK)
    for i, line in enumerate(lines):
        draw.text((x + 22, y + 48 + 26 * i), line, font=font(18), fill=MUTED)
    return y + h + 16


def main(out_path: str) -> None:
    raw = sample_dirty_sales()
    quality = quality_report(raw)
    _cleaned, report = clean_dataframe(raw)
    assert len(raw) == 52 and report["after_rows"] == 48

    img = Image.new("RGB", (1180, 900), BG)
    d = ImageDraw.Draw(img)
    d.text((40, 28), "SheetSetu Update 7 — phone flow fix", font=font(34, True), fill=DARK)
    d.text((40, 76), "Rendered preview (not a live screenshot) · real sample numbers",
           font=font(20), fill=MUTED)

    # Phone 1: Step 1
    y = phone(d, 60, 130, 500, 720, "Step 1 / 7 · Upload")
    y = card(d, 90, y, 440, "Bina file ke demo",
             "Sample dirty sales data ek click me load karo — duplicates, "
             "missing values sab ke saath.")
    y = button(d, 90, y, 440, "Sample data load karo")
    d.text((90, y + 6), "Tap karte hi khud Step 2 khulega ↓",
           font=font(19, True), fill=TEAL)
    y += 56
    y = card(d, 90, y, 440, "Apni file upload karo",
             ".xlsx, .xls ya .csv — upload hote hi Step 2 · Clean khul jayega.")
    y = button(d, 90, y, 440, "Agla step: Clean →", primary=False)

    # Arrow
    d.text((578, 460), "→", font=font(64, True), fill=CORAL)

    # Phone 2: auto-landed Step 2
    y = phone(d, 640, 130, 500, 720, "Step 2 / 7 · Clean")
    d.rounded_rectangle([670, y, 1110, y + 86], 14, fill=GREEN_BG)
    for i, line in enumerate(wrap(
            d, "Sample data load ho gaya (52 rows) — ye raha Step 2 · Clean.",
            font(18, True), 400)):
        d.text((690, y + 14 + 26 * i), line, font=font(18, True), fill=DARK)
    y += 102
    stats = [("Rows", str(quality["rows"])), ("Columns", str(quality["cols"])),
             ("Missing", str(quality["total_missing"])),
             ("Duplicates", str(quality["duplicate_rows"]))]
    for i, (label, value) in enumerate(stats):
        bx = 670 + (i % 2) * 226
        by = y + (i // 2) * 104
        d.rounded_rectangle([bx, by, bx + 214, by + 92], 14, fill=CARD,
                            outline=BORDER, width=2)
        d.text((bx + 18, by + 12), label, font=font(17), fill=MUTED)
        d.text((bx + 18, by + 40), value, font=font(32, True), fill=DARK)
    y += 224
    y = button(d, 670, y, 440, "Ek click Auto-Clean chalao")
    d.text((670, y + 2),
           f"Result: {report['before_rows']} → {report['after_rows']} rows · "
           f"{report['before_cols']} → {report['after_cols']} cols",
           font=font(18, True), fill=TEAL)
    y += 44
    y = button(d, 670, y, 440, "Agla step: Formula Builder →")

    img.save(out_path)
    print(out_path)


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "sheetsetu-update7-preview.png")
