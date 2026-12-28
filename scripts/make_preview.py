"""Render a phone-friendly preview image from ACTUAL SheetSetu output.

Used when a real browser screenshot is unavailable. The image is
labelled as a rendered preview (not a live screenshot) and every number
in it is computed by running the real sample pipeline.
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from PIL import Image, ImageDraw, ImageFont

from sheetsetu.formula import answer_query
from sheetsetu.insights import rule_based_insights
from sheetsetu.pivot_charts import make_pivot
from sheetsetu.quality import clean_dataframe, quality_report
from sheetsetu.templates import sample_dirty_sales

TEAL = (15, 118, 110)
DARK_TEAL = (19, 78, 74)
INDIGO = (55, 48, 163)
CORAL = (255, 107, 74)
BG = (240, 253, 250)
CARD = (255, 255, 255)
MUTED = (71, 85, 105)
BORDER = (204, 251, 241)

FONT_DIR = "/usr/share/fonts/truetype/dejavu"


def font(size: int, bold: bool = False, mono: bool = False) -> ImageFont.FreeTypeFont:
    name = "DejaVuSansMono-Bold.ttf" if mono and bold else \
        "DejaVuSansMono.ttf" if mono else \
        "DejaVuSans-Bold.ttf" if bold else "DejaVuSans.ttf"
    return ImageFont.truetype(f"{FONT_DIR}/{name}", size)


def rounded(draw, box, radius, fill, outline=None, width=1):
    draw.rounded_rectangle(box, radius=radius, fill=fill, outline=outline, width=width)


def main(out_path: str) -> None:
    raw = sample_dirty_sales()
    quality = quality_report(raw)
    cleaned, report = clean_dataframe(raw)
    formula = answer_query("har city ki total sales", cleaned)
    pivot = make_pivot(cleaned, "City", "Sales", "sum")
    insights = rule_based_insights(cleaned)

    W, H = 1200, 1930
    img = Image.new("RGB", (W, H), BG)
    draw = ImageDraw.Draw(img, "RGBA")

    # Hero with teal -> indigo gradient and a coral "bridge arc".
    hero_h = 360
    for x in range(W):
        t = x / W
        color = tuple(int(TEAL[i] + (INDIGO[i] - TEAL[i]) * t) for i in range(3))
        draw.line([(x, 0), (x, hero_h)], fill=color)
    for radius, alpha in [(300, 90), (240, 70), (180, 55)]:
        draw.ellipse([W - radius, -radius // 2, W + radius, radius + radius // 2],
                     outline=CORAL + (alpha,), width=26)
    draw.text((60, 52), "SheetSetu", font=font(76, bold=True), fill=(255, 255, 255))
    draw.text((62, 145), "Raw Excel do, ready report lo.", font=font(44, bold=True),
              fill=(253, 186, 155))
    draw.text((62, 212), "Ek click clean  ·  plain language formula  ·  lookup",
              font=font(30), fill=(204, 251, 241))
    draw.text((62, 256), "charts  ·  insights  ·  Excel export with live formulas",
              font=font(30), fill=(204, 251, 241))
    rounded(draw, (60, 302, 520, 340), 19, (255, 255, 255, 38))
    draw.text((78, 309), "DATA ANALYTICS AUTOMATOR", font=font(20, bold=True),
              fill=(255, 255, 255))

    y = hero_h + 36
    # Step chips
    steps = ["1 Upload", "2 Clean", "3 Formula", "4 Connect", "5 Charts", "6 Insights", "7 Export"]
    x = 60
    for step in steps:
        w = int(draw.textlength(step, font=font(22, bold=True))) + 34
        rounded(draw, (x, y, x + w, y + 44), 22, CARD, BORDER, 2)
        draw.text((x + 17, y + 9), step, font=font(22, bold=True), fill=DARK_TEAL)
        x += w + 12
    y += 76

    # Clean card with real before/after numbers.
    rounded(draw, (60, y, W - 60, y + 210), 24, CARD, BORDER, 2)
    draw.rectangle([60, y + 24, 70, y + 186], fill=CORAL)
    draw.text((100, y + 26), "Ek click Auto-Clean (sample data)", font=font(34, bold=True),
              fill=DARK_TEAL)
    metrics = [
        (f"{report['before_rows']} -> {report['after_rows']}", "rows"),
        (f"{report['before_cols']} -> {report['after_cols']}", "columns"),
        (str(quality["duplicate_rows"]), "duplicates hataye"),
        (str(quality["total_missing"]), "missing cells mile"),
    ]
    mx = 100
    for value, label in metrics:
        draw.text((mx, y + 86), value, font=font(42, bold=True), fill=TEAL)
        draw.text((mx, y + 140), label, font=font(23), fill=MUTED)
        mx += 262
    y += 246

    # Formula card with real result table.
    rounded(draw, (60, y, W - 60, y + 470), 24, CARD, BORDER, 2)
    draw.rectangle([60, y + 24, 70, y + 446], fill=CORAL)
    draw.text((100, y + 26), 'Formula Builder: "har city ki total sales"',
              font=font(34, bold=True), fill=DARK_TEAL)
    draw.text((100, y + 76), "Result ke saath asli Excel formula bhi:",
              font=font(26), fill=MUTED)
    ty = y + 126
    for _, row in formula.result_table.iterrows():
        draw.text((100, ty), str(row["City"]), font=font(30, bold=True), fill=DARK_TEAL)
        draw.text((330, ty), f"Rs {row['Total Sales']:,.0f}", font=font(30), fill=(31, 41, 55))
        draw.text((560, ty + 3), str(row["Excel Formula"]), font=font(22, mono=True),
                  fill=INDIGO)
        ty += 56
    y += 506

    # Pivot bar chart from real pivot values.
    rounded(draw, (60, y, W - 60, y + 430), 24, CARD, BORDER, 2)
    draw.rectangle([60, y + 24, 70, y + 406], fill=CORAL)
    draw.text((100, y + 26), "Auto Pivot + Chart: City wise total Sales",
              font=font(34, bold=True), fill=DARK_TEAL)
    max_value = float(pivot["Total Sales"].max())
    by = y + 104
    for _, row in pivot.iterrows():
        bar_w = int(560 * float(row["Total Sales"]) / max_value)
        draw.text((100, by + 6), str(row["City"]), font=font(27, bold=True), fill=DARK_TEAL)
        rounded(draw, (300, by, 300 + bar_w, by + 42), 10, TEAL)
        draw.text((316 + bar_w, by + 6), f"Rs {row['Total Sales']:,.0f}",
                  font=font(25), fill=MUTED)
        by += 62
    y += 466

    # Insight line (real, from rule-based insights).
    rounded(draw, (60, y, W - 60, y + 118), 24, (236, 253, 245), BORDER, 2)
    draw.text((100, y + 24), "Insight:", font=font(28, bold=True), fill=DARK_TEAL)
    insight = next((line for line in insights if "sabse aage" in line), insights[0])
    draw.text((100, y + 64), insight.replace("₹", "Rs "), font=font(27), fill=(31, 41, 55))

    draw.text((60, H - 52),
              "Rendered preview from actual SheetSetu sample output — not a live screenshot.",
              font=font(21), fill=MUTED)
    img.save(out_path)
    print(f"preview saved: {out_path}")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "sheetsetu-preview.png")
