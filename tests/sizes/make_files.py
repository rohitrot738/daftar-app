"""Write files of 1, 5 and 20 MB like people have them. sizes.mjs opens and saves them; they are not committed.

usage: make_files.py <output folder>
"""
import io
import random
import sys
from pathlib import Path

import openpyxl
from docx import Document
from docx.shared import Inches
from PIL import Image
from pptx import Presentation

SIZES = [1, 5, 20]  # MB
MB = 1_000_000
WORDS = "विभाग कार्यालय आवेदन दिनांक विषय महोदय सूचना बैठक रिपोर्ट भुगतान कर्मचारी अवकाश स्वीकृति राशि बजट परियोजना प्रगति जिला सड़क निर्माण विद्यालय छात्र शिक्षक परीक्षा परिणाम आदेश पत्र संख्या के में को से और है था की का यह पर लिए तथा किया गया जाए".split()
NAMES = "राजेश सुनीता अमित पूजा विकास रेखा मनोज कविता संजय अनीता दीपक सीमा राहुल मीना अजय गीता".split()
PLACES = "पटना रांची लखनऊ जयपुर भोपाल दिल्ली इंदौर कानपुर".split()

chance = random.Random(1)


def photo(size):
    """A picture of 12 megapixels, as a phone takes it, in a JPEG of so many bytes."""
    width, height = 4000, 3000
    noise = Image.effect_noise((width // 2, height // 2), 60).resize((width, height))
    light = Image.linear_gradient("L").resize((width, height))
    picture = Image.merge("RGB", [Image.blend(light, noise, share) for share in (0.35, 0.3, 0.25)])
    low, high = 1, 95
    while True:
        quality, out = (low + high) // 2, io.BytesIO()
        picture.save(out, "JPEG", quality=quality)
        if high - low < 2:
            out.seek(0)
            return out
        low, high = (quality, high) if out.tell() < size else (low, quality)


def photos(size):
    count = max(1, round(size / 2.5))
    return [photo(size * MB / count) for _ in range(count)]


def text(words):
    return " ".join(chance.choice(WORDS) for _ in range(words)) + "।"


def document_with_photos(path, size):
    file = Document()
    file.add_heading("निरीक्षण रिपोर्ट", 0)
    for number, picture in enumerate(photos(size), 1):
        file.add_heading(f"स्थान {number}", 1)
        file.add_paragraph(text(60))
        file.add_picture(picture, width=Inches(6))
    file.save(path)


def long_document(path, pages):
    file = Document()
    for page in range(pages):
        file.add_heading(f"भाग {page + 1}", 1)
        for _ in range(4):
            file.add_paragraph(text(90))
    file.save(path)


def document_with_table(path, rows):
    file = Document()
    table = file.add_table(rows, 8)
    table.style = "Table Grid"
    for number, row in enumerate(table._tbl.tr_lst, 1):  # table.rows would count all rows for each
        for cell, value in zip(row.tc_lst, [number, *(chance.choice(words) for words in (NAMES, PLACES, WORDS, WORDS, WORDS, WORDS)), chance.randint(1, 9999)]):
            cell.p_lst[0].add_r().text = str(value)
    file.save(path)


def sheet(path, rows):
    file = openpyxl.Workbook(write_only=True)
    page = file.create_sheet("बिक्री")
    page.append(["क्रम", "तारीख़", "नाम", "शहर", "मात्रा", "दर", "राशि", "कर", "कुल", "टिप्पणी"])
    for row in range(2, rows + 2):
        page.append([row - 1, f"{chance.randint(1, 28):02}-{chance.randint(1, 12):02}-2026", f"{chance.choice(NAMES)} {chance.randint(1, 9999)}", chance.choice(PLACES),
                     chance.randint(1, 500), chance.randint(100, 99999) / 100, f"=E{row}*F{row}", f"=G{row}*0.18", f"=G{row}+H{row}", chance.choice(WORDS)])
    file.save(path)


def presentation(path, size):
    file = Presentation()
    for number, picture in enumerate(photos(size), 1):
        slide = file.slides.add_slide(file.slide_layouts[5])
        slide.shapes.title.text = f"स्थान {number}"
        slide.shapes.add_picture(picture, Inches(1.5), Inches(1.8), width=Inches(7))
    file.save(path)


if __name__ == "__main__":
    folder = Path(sys.argv[1])
    folder.mkdir(parents=True, exist_ok=True)
    for size in SIZES:
        document_with_photos(folder / f"photos-{size}.docx", size)
        presentation(folder / f"photos-{size}.pptx", size)
        sheet(folder / f"cells-{size}.xlsx", size * 14_300)
    for pages in (100, 500, 2000):
        long_document(folder / f"pages-{pages}.docx", pages)
    for rows in (200, 1000, 4000):
        document_with_table(folder / f"rows-{rows}.docx", rows)
    for file in sorted(folder.iterdir()):
        print(f"{file.stat().st_size / MB:6.1f} MB  {file.name}")
