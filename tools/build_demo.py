"""Build report previews and a silent walkthrough from the CI-generated PDF."""

import csv
import json
import subprocess
import textwrap
import xml.etree.ElementTree as ET
from decimal import Decimal
from pathlib import Path

from PIL import Image, ImageChops, ImageDraw, ImageFont, ImageOps

ROOT = Path("sample-report")
WIDTH, HEIGHT = 1280, 720
FONT_DIR = Path("/usr/share/fonts/truetype/dejavu")
TITLE_FONT = ImageFont.truetype(str(FONT_DIR / "DejaVuSans-Bold.ttf"), 30)
BODY_FONT = ImageFont.truetype(str(FONT_DIR / "DejaVuSans.ttf"), 21)
SMALL_FONT = ImageFont.truetype(str(FONT_DIR / "DejaVuSans.ttf"), 17)
LINK = "github.com/Maybereaper/expense-report"


def canvas(title, subtitle):
    image = Image.new("RGB", (WIDTH, HEIGHT), "#F3F5F7")
    draw = ImageDraw.Draw(image)
    draw.text((42, 24), title, font=TITLE_FONT, fill="#233B50")
    draw.text((42, 68), subtitle, font=BODY_FONT, fill="#40566A")
    draw.text((42, 682), LINK, font=SMALL_FONT, fill="#40566A")
    return image


def report_frame(page, title, subtitle):
    image = canvas(title, subtitle)
    with Image.open(ROOT / f"preview-{page}.png") as source:
        source = source.convert("RGB")
        # Remove the PDF's empty margins, keeping the rendered sheet content.
        content = ImageChops.difference(source, Image.new("RGB", source.size, "white")).getbbox()
        if content:
            source = source.crop(content)
        source = ImageOps.contain(source, (1196, 540))
        image.paste(source, ((WIDTH - source.width) // 2, 116))
    return image


def build_video():
    with Path("examples/expenses.csv").open(newline="", encoding="utf-8") as source:
        rows = list(csv.DictReader(source))
    total = sum((Decimal(row["amount"]) for row in rows), Decimal("0.00"))
    intro = canvas("Expense CSV to Excel", f"{len(rows)} synthetic transactions. EUR {total:,.2f} in total.")
    draw = ImageDraw.Draw(intro)
    command = "python expense_report.py examples/expenses.csv --budgets examples/budgets.csv --output expense-report.xlsx"
    draw.rounded_rectangle((42, 138, 1238, 348), radius=8, fill="#233B50")
    for index, line in enumerate(textwrap.wrap(command, 88)):
        draw.text((66, 166 + index * 34), line, font=BODY_FONT, fill="white")
    draw.text((66, 278), "Inputs: expenses.csv and budgets.csv", font=BODY_FONT, fill="#DCE7EF")
    draw.text((42, 390), "Monthly totals, cost centers, and budget comparisons", font=BODY_FONT, fill="#233B50")
    closing = canvas("Inspect the report and its calculations", "Python, openpyxl, and standard-library tests")
    draw = ImageDraw.Draw(closing)
    for index, line in enumerate([
        "Refunds reduce the matching totals.",
        "Missing budgets and zero budgets remain distinct.",
        "Literal labels stay separate, including 001 and 1.",
        "Rebuild after adding rows or changing groups.",
        "python -m unittest discover -s tests -v",
    ]):
        draw.text((60, 166 + index * 76), line, font=BODY_FONT, fill="#233B50")
    scenes = [
        (intro, 8),
        (report_frame(1, "Monthly and category totals", "The Summary sheet includes refunds."), 12),
        (report_frame(3, "Monthly spending by cost center", "Operations, Sales, and Engineering remain separate."), 10),
        (report_frame(4, "Budget versus actual", "Blank means no budget. Zero is an explicit limit."), 12),
        (closing, 8),
    ]
    manifest = []
    for index, (image, duration) in enumerate(scenes):
        path = ROOT / f"scene-{index}.png"
        image.save(path)
        manifest.extend([f"file '{path.name}'", f"duration {duration}"])
    manifest.append(f"file 'scene-{len(scenes) - 1}.png'")
    (ROOT / "scenes.txt").write_text("\n".join(manifest) + "\n", encoding="utf-8")
    subprocess.run(["ffmpeg", "-y", "-f", "concat", "-safe", "0", "-i", str(ROOT / "scenes.txt"),
                    "-vf", "tpad=stop_mode=clone:stop_duration=1,fps=25,format=yuv420p", "-t", "50",
                    "-c:v", "libx264", "-movflags", "+faststart",
                    str(ROOT / "walkthrough.mp4")], check=True, capture_output=True, timeout=120)
    probe = subprocess.run(["ffprobe", "-v", "error", "-show_entries", "format=duration:stream=width,height,codec_type",
                            "-of", "json", str(ROOT / "walkthrough.mp4")],
                           check=True, capture_output=True, text=True, timeout=10)
    metadata = json.loads(probe.stdout)
    video = next(stream for stream in metadata["streams"] if stream["codec_type"] == "video")
    print(f"Walkthrough: {video['width']}x{video['height']}, {metadata['format']['duration']} seconds")
    if (video["width"], video["height"]) != (WIDTH, HEIGHT) or not 50 <= float(metadata["format"]["duration"]) <= 50.2:
        raise RuntimeError(f"Walkthrough metadata is incorrect: {metadata}")


def main():
    for page, name in enumerate(["summary", "transactions", "cost-centers", "budget"], 1):
        path = ROOT / f"{name}.svg"
        subprocess.run(["pdftocairo", "-f", str(page), "-l", str(page), "-svg",
                        str(ROOT / "expense-report.pdf"), str(path)], check=True)
        with Image.open(ROOT / f"preview-{page}.png") as source:
            source = source.convert("RGB")
            bbox = ImageChops.difference(source, Image.new("RGB", source.size, "white")).getbbox()
            if bbox is None:
                raise RuntimeError(f"Report page {page} is empty")
            tree = ET.parse(path)
            root = tree.getroot()
            _, _, page_width, page_height = map(float, root.attrib["viewBox"].split())
            left = max(0, bbox[0] - 14) * page_width / source.width
            top = max(0, bbox[1] - 14) * page_height / source.height
            right = min(source.width, bbox[2] + 14) * page_width / source.width
            bottom = min(source.height, bbox[3] + 14) * page_height / source.height
        width, height = right - left, bottom - top
        root.set("viewBox", f"{left} {top} {width} {height}")
        root.set("width", f"{width}pt")
        root.set("height", f"{height}pt")
        namespace = "http://www.w3.org/2000/svg"
        ET.register_namespace("", namespace)
        ET.register_namespace("xlink", "http://www.w3.org/1999/xlink")
        root.insert(0, ET.Element(f"{{{namespace}}}rect", x=str(left), y=str(top),
                                 width=str(width), height=str(height), fill="white"))
        tree.write(path, encoding="utf-8", xml_declaration=True)
    build_video()
    print("Saved four report previews and a silent 50-second walkthrough.")


if __name__ == "__main__":
    main()
