"""Write the sample files used by the tests. They are committed; run this only to change them.

usage: make_fixtures.py <output folder>

Also needed, once: msoffcrypto-tool -e -p 1234 sample.docx password.docx
                   soffice --headless --convert-to doc sample.docx  (then rename it to old.doc)
                   soffice --headless --convert-to pdf sample.docx  (then rename it to hindi.pdf)
"""
import datetime
import io
import re
import struct
import sys
import zipfile
import zlib
from pathlib import Path

import openpyxl
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_UNDERLINE
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches
from openpyxl.chart import BarChart, BubbleChart, Reference, Series
from openpyxl.drawing.image import Image
from openpyxl.styles import Border, Font, PatternFill, Side
from pptx import Presentation
from pptx.chart.data import BubbleChartData, CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_UNDERLINE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls


def png(width, height, colour):
    def chunk(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
    rows = b"".join(b"\0" + bytes(colour) * width for _ in range(height))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(rows)) + chunk(b"IEND", b""))


def wmf(width, height, colour):
    """A filled rectangle in the old drawing format of Windows."""
    def record(function, data=b""):
        return struct.pack("<IH", 3 + len(data) // 2, function) + data
    records = [record(0x020B, struct.pack("<2h", 0, 0)), record(0x020C, struct.pack("<2h", height, width)),
               record(0x02FC, struct.pack("<H4BH", 0, *colour, 0, 0)), record(0x012D, struct.pack("<H", 0)),
               record(0x041B, struct.pack("<4h", height, width, 0, 0)), record(0)]
    body = b"".join(records)
    place = struct.pack("<IH4hHI", 0x9AC6CDD7, 0, 0, 0, width, height, 96, 0)
    check = 0
    for number in struct.unpack("<10H", place):
        check ^= number
    return (place + struct.pack("<H", check)
            + struct.pack("<HHHIHIH", 1, 9, 0x0300, 9 + len(body) // 2, 1, max(map(len, records)) // 2, 0) + body)


def emf(width, height, colour):
    """The same in the newer one."""
    def record(kind, data):
        return struct.pack("<II", kind, 8 + len(data)) + data
    drawing = (record(39, struct.pack("<II4BI", 1, 0, *colour, 0, 0)) + record(37, struct.pack("<I", 1))
               + record(43, struct.pack("<4i", 0, 0, width, height)) + record(14, struct.pack("<III", 0, 16, 20)))
    return record(1, struct.pack("<8iIIIIHHIII4i", 0, 0, width, height, 0, 0, width * 2540 // 96, height * 2540 // 96,
                                 0x464D4520, 0x10000, 88 + len(drawing), 5, 2, 0, 0, 0, 0, 1024, 768, 271, 203)) + drawing


PICTURE = png(120, 80, (30, 120, 200))


def word(path):
    document = Document()
    document.add_heading("मासिक रिपोर्ट", 1)
    paragraph = document.add_paragraph("यह एक परीक्षण दस्तावेज़ है। ")
    paragraph.add_run("मोटा").bold = True
    paragraph.add_run(" और ")
    paragraph.add_run("तिरछा").italic = True
    paragraph.add_run(" text in English.")
    document.add_paragraph("बीच में").alignment = WD_ALIGN_PARAGRAPH.CENTER
    for item in ("पहला", "दूसरा"):
        document.add_paragraph(item, style="List Bullet")
    table = document.add_table(rows=2, cols=3)
    table.style = "Table Grid"
    for cells, values in zip((row.cells for row in table.rows), (("नाम", "संख्या", "शहर"), ("राम", "12", "दिल्ली"))):
        for cell, value in zip(cells, values):
            cell.text = value
    document.add_picture(io.BytesIO(PICTURE), width=Inches(1.5))
    document.sections[0].header.paragraphs[0].text = "ऊपर की पंक्ति"
    document.save(path)


def sheet(path):
    book = openpyxl.Workbook()
    first = book.active
    first.title = "बिक्री"
    for row in (("माह", "राशि"), ("जनवरी", 1200), ("फ़रवरी", 1500.5), ("मार्च", 900), ("कुल", "=SUM(B2:B4)")):
        first.append(row)
    first["A1"].font = Font(bold=True, color="FFFFFF")
    first["A1"].fill = PatternFill("solid", fgColor="1F4E79")
    first["B3"].number_format = "#,##0.00"
    first["B5"].border = Border(top=Side(style="thin"))
    first["D1"] = "जोड़ा हुआ"
    first.merge_cells("D1:E1")
    chart = BarChart()
    chart.add_data(Reference(first, min_col=2, min_row=1, max_row=4), titles_from_data=True)
    chart.set_categories(Reference(first, min_col=1, min_row=2, max_row=4))
    first.add_chart(chart, "D3")
    book.create_sheet("दूसरी")["A1"] = "='बिक्री'!B5*2"
    book.save(path)


def slides(path):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[0])
    slide.shapes.title.text = "नमस्ते भारत"
    slide.placeholders[1].text = "दूसरी पंक्ति"
    slide = deck.slides.add_slide(deck.slide_layouts[1])
    slide.shapes.title.text = "सूची"
    slide.placeholders[1].text = "पहला बिंदु\nदूसरा बिंदु"
    slide.shapes.add_picture(io.BytesIO(PICTURE), 4572000, 3657600, 1828800)
    deck.save(path)


COLOURS = ((200, 30, 30), (30, 150, 60), (30, 60, 200), (220, 160, 0))


def pictures_in_word():
    document = Document()
    document.add_paragraph("चार चित्र")
    for colour in COLOURS:
        document.add_picture(io.BytesIO(png(120, 80, colour)), width=Inches(1.25))
    return document


def pictures_in_sheet():
    book = openpyxl.Workbook()
    book.active["A1"] = "चार चित्र"
    for number, colour in enumerate(COLOURS):
        book.active.add_image(Image(io.BytesIO(png(120, 80, colour))), f"B{2 + 5 * number}")
    return book


def pictures_on_slide():
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text = "चार चित्र"
    for number, colour in enumerate(COLOURS):
        slide.shapes.add_picture(io.BytesIO(png(120, 80, colour)), 457200 + 2057400 * number, 2743200, 1828800)
    return deck


def parts_of(file):
    """The parts of a file from a library here, to change what the library can't: {name: bytes}."""
    source = io.BytesIO()
    file.save(source)
    with zipfile.ZipFile(source) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


def write(parts, path):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            archive.writestr(name, data)


def know(parts, **kinds):
    """Tells the file what some endings mean."""
    added = "".join(f'<Default Extension="{ending}" ContentType="{kind}"/>' for ending, kind in kinds.items())
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(b"<Default ", f"{added}<Default ".encode(), 1)


def with_drawings(file, path):
    """Saves the file with a drawing in place of each PNG: a WMF, an EMF, a WMF, an EMF."""
    parts = parts_of(file)
    know(parts, wmf="image/x-wmf", emf="image/x-emf")
    for number, colour in enumerate(COLOURS, 1):
        kind = (wmf, emf)[(number - 1) % 2]
        rename(parts, f"image{number}.png", f"image{number}.{kind.__name__}")
        parts[picture(parts, number)] = kind(120, 80, colour)
    write(parts, path)


def picture(parts, number):
    return next(name for name in parts if f"/media/image{number}." in name)


def rename(parts, old, new):
    for name in list(parts):
        if name.endswith(".rels"):
            parts[name] = parts[name].replace(f"media/{old}".encode(), f"media/{new}".encode())
        elif name.endswith(f"/media/{old}"):
            parts[name.replace(old, new)] = parts.pop(name)


def without_pictures(file, path):
    """Saves the file with only the fourth picture left. The first is a PDF with a PNG for other programs, as Office on a
    Mac writes it, the second is kept on another computer, and the third is missing."""
    parts = parts_of(file)
    know(parts, pdf="application/pdf")
    parts[picture(parts, 1).replace(".png", ".pdf")] = b"%PDF-1.4\n1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj 2 0 obj<</Type/Pages/Count 0/Kids[]>>endobj\ntrailer<</Root 1 0 R>>\n%%EOF\n"
    del parts[picture(parts, 2)], parts[picture(parts, 3)]
    for name in [name for name in parts if name.endswith(".rels") and b"media/image1.png" in parts[name]]:
        user = name.replace("_rels/", "").removesuffix(".rels")
        rels, xml = parts[name].decode(), parts[user].decode()
        link, id = link_to(rels, "image1.png")
        rels = rels.replace(link, link + link.replace("image1.png", "image1.pdf").replace(f'"{id}"', '"pdf"'))
        fill = next(fill for fill in re.findall(r"<(?:\w+:)?blipFill.*?</(?:\w+:)?blipFill>", xml, re.DOTALL) if f'"{id}"' in fill)
        xml = xml.replace(fill, f"""<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice \
xmlns:ma="http://schemas.microsoft.com/office/mac/drawingml/2008/main" Requires="ma">{fill.replace(f'"{id}"', '"pdf"')}</mc:Choice>\
<mc:Fallback>{fill}</mc:Fallback></mc:AlternateContent>""")
        link, id = link_to(rels, "image2.png")
        rels = rels.replace(link, re.sub(r'Target="[^"]*"', 'Target="file:///C:/logo.png" TargetMode="External"', link))
        parts[name], parts[user] = rels.encode(), xml.replace(f'r:embed="{id}"', f'r:link="{id}"').encode()
    write(parts, path)


def link_to(rels, picture):
    """The relationship with a picture and its id."""
    link = re.search(rf'<Relationship [^>]*media/{re.escape(picture)}"[^>]*>', rels)[0]
    return link, re.search(r'Id="(\w+)"', link)[1]


def web_page(path):
    """A document with a whole web page inside it. Mail programs and databases write such files."""
    document = Document()
    document.add_paragraph("पहले")
    page = Part(PackURI("/word/page1.htm"), "text/html", "<html><body><p>वेब पेज से <b>मोटा</b></p></body></html>".encode(), document.part.package)
    place = OxmlElement("w:altChunk")
    place.set(qn("r:id"), document.part.relate_to(page, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk"))
    document.paragraphs[-1]._p.addnext(place)
    document.add_paragraph("बाद में")
    document.save(path)


# Three files with things that the engine makes simpler than they were.
def simpler_word(path):
    document = Document()
    total = document.add_paragraph("कुल ").add_run("1200")
    total.underline = WD_UNDERLINE.DOUBLE
    comment = document.add_comment(total, "यहाँ देखें", author="राम", initials="रा").paragraphs[0]
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), comment.part.relate_to("https://example.com/", RELATIONSHIP_TYPE.HYPERLINK, is_external=True))
    link.append(comment.runs[-1]._r)
    comment._p.append(link)
    document.save(path)


def simpler_sheet(path):
    book = openpyxl.Workbook()
    for row in ((1, 2, 3), (2, 4, 5), (3, 1, 9)):
        book.active.append(row)
    x, y, size = (Reference(book.active, min_col=column, min_row=1, max_row=3) for column in (1, 2, 3))
    chart = BubbleChart()
    chart.series.append(Series(values=y, xvalues=x, zvalues=size))
    book.active.add_chart(chart, "E2")
    parts = parts_of(book)
    know(parts, png="image/png")
    parts["xl/media/image1.png"] = PICTURE  # behind the cells
    for name, place, more in (
            ("xl/worksheets/_rels/sheet1.xml.rels", b"</Relationships>", f'<Relationship Id="behind" Type="{RELATIONSHIP_TYPE.IMAGE}" Target="/xl/media/image1.png"/>'),
            ("xl/worksheets/sheet1.xml", b"</worksheet>", f'<picture xmlns:r="{"http://schemas.openxmlformats.org/officeDocument/2006/relationships"}" r:id="behind"/>')):
        parts[name] = parts[name].replace(place, more.encode() + place)
    write(parts, path)


def simpler_slides(path):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text = "कुल"
    slide.shapes.title.text_frame.paragraphs[0].runs[0].font.underline = MSO_UNDERLINE.DOUBLE_LINE
    data = BubbleChartData()
    series = data.add_series("बिक्री")
    for point in ((1, 2, 3), (2, 4, 5), (3, 1, 9)):
        series.add_data_point(*point)
    slide.shapes.add_chart(XL_CHART_TYPE.BUBBLE, 914400, 1828800, 6858000, 3657600, data)
    deck.save(path)


def new_charts(path):
    """Two charts of the kinds that came with Excel 2016, without the parts with their colours: a waterfall and a box plot."""
    book = openpyxl.Workbook()
    for row in ("शुरू", 100), ("आय", 40), ("ख़र्च", -30), ("अंत", 110):
        book.active.append(row)
    for place in "D2", "D18":
        chart = BarChart()
        chart.add_data(Reference(book.active, min_col=2, min_row=1, max_row=4))
        book.active.add_chart(chart, place)
    parts = parts_of(book)
    points = [[f'<cx:pt idx="{i}">{row[column].value}</cx:pt>' for i, row in enumerate(book.active.rows)] for column in (0, 1)]
    for number, kind, look in (1, "waterfall", '<cx:subtotals><cx:idx val="3"/></cx:subtotals>'), (2, "boxWhisker", '<cx:statistics quartileMethod="exclusive"/>'):
        del parts[f"xl/charts/chart{number}.xml"]
        parts[f"xl/charts/chartEx{number}.xml"] = f"""<cx:chartSpace xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" \
xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chartData><cx:data id="0">\
<cx:strDim type="cat"><cx:f>Sheet!$A$1:$A$4</cx:f><cx:lvl ptCount="4">{"".join(points[0])}</cx:lvl></cx:strDim>\
<cx:numDim type="val"><cx:f>Sheet!$B$1:$B$4</cx:f><cx:lvl ptCount="4" formatCode="General">{"".join(points[1])}</cx:lvl></cx:numDim>\
</cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="{kind}" uniqueId="{{00000000-0000-4000-8000-00000000000{number}}}">\
<cx:dataId val="0"/><cx:layoutPr>{look}</cx:layoutPr></cx:series></cx:plotAreaRegion><cx:axis id="0"><cx:catScaling gapWidth="0.5"/><cx:tickLabels/></cx:axis>\
<cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis></cx:plotArea></cx:chart></cx:chartSpace>""".encode()
    frame = re.compile(rb"<xdr:graphicFrame.*?</xdr:graphicFrame>|<graphicFrame.*?</graphicFrame>", re.DOTALL)
    parts["xl/drawings/drawing1.xml"] = frame.sub(lambda found: b'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
        b'<mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">'
        + re.sub(rb'<c:chart xmlns:c="[^"]*"', b'<cx:chart xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"', found[0])
        .replace(b"http://schemas.openxmlformats.org/drawingml/2006/chart", b"http://schemas.microsoft.com/office/drawing/2014/chartex")
        + b"</mc:Choice></mc:AlternateContent>", parts["xl/drawings/drawing1.xml"])
    for name, old, new in (
            ("xl/drawings/_rels/drawing1.xml.rels", RELATIONSHIP_TYPE.CHART, "http://schemas.microsoft.com/office/2014/relationships/chartEx"),
            ("[Content_Types].xml", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", "application/vnd.ms-office.chartex+xml")):
        parts[name] = parts[name].replace(old.encode(), new.encode()).replace(b"/charts/chart", b"/charts/chartEx")
    write(parts, path)


# Light that comes from a corner. What is outside of the shape has no colour of its own.
FROM_CORNER = """<{0}:gradFill flip="none" rotWithShape="1"><{0}:gsLst><{0}:gs {1}pos="0">{2}</{0}:gs><{0}:gs {1}pos="100000">{3}</{0}:gs></{0}:gsLst>\
<{0}:path {1}path="circle"><{0}:fillToRect {1}l="100000" {1}t="100000"/></{0}:path>{4}</{0}:gradFill>"""


def put_chart(document, part):
    inline = document.add_picture(io.BytesIO(PICTURE), Inches(5), Inches(3))._inline
    graphic = inline.graphic.graphicData
    graphic.remove(graphic.pic)
    graphic.set("uri", "http://schemas.openxmlformats.org/drawingml/2006/chart")
    graphic.append(parse_xml(f'<c:chart {nsdecls("c", "r")} r:id="{document.part.relate_to(part, RELATIONSHIP_TYPE.CHART)}"/>'))


def chart_with_a_book(path):
    """A chart in a document. The workbook in it has a formula and a second sheet."""
    data = CategoryChartData()
    data.categories = "दिल्ली", "पटना", "जयपुर"
    data.add_series("बिक्री", (3, 5, 8))
    data.add_series("ख़र्च", (2, 4, 1))
    deck = Presentation()
    chart = deck.slides.add_slide(deck.slide_layouts[5]).shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, 914400, 1828800, 6858000, 3657600, data).chart
    book = openpyxl.load_workbook(io.BytesIO(chart.part.chart_workbook.xlsx_part.blob))
    book.active["C4"] = "=B4-7"
    book.create_sheet("नोट")["A1"] = "मेरा हिसाब"
    file = io.BytesIO()
    book.save(file)
    document = Document()
    document.add_paragraph("चार्ट")
    part = Part(PackURI("/word/charts/chart1.xml"), chart.part.content_type, b"", document.part.package)
    inner = Part(PackURI("/word/embeddings/Microsoft_Excel_Sheet1.xlsx"), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", file.getvalue(), document.part.package)
    link = part.relate_to(inner, RELATIONSHIP_TYPE.PACKAGE)
    part._blob = re.sub(rb'(<c:externalData[^>]* r:id=")[^"]*', rb"\g<1>" + link.encode(), chart.part.blob)
    put_chart(document, part)
    document.save(path)


SENTENCES = """\
<w:p><w:r><w:t>योजना</w:t></w:r></w:p>
<w:p><w:r><w:t xml:space="preserve">पहली पंक्ति में </w:t></w:r><w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="1"/><w:r><w:t>एक बात</w:t></w:r>\
<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>\
<w:r><w:t xml:space="preserve"> है</w:t></w:r></w:p>
<w:p><w:r><w:t xml:space="preserve">दूसरी पंक्ति में </w:t></w:r><w:commentRangeStart w:id="2"/><w:r><w:t>और बात</w:t></w:r><w:commentRangeEnd w:id="2"/>\
<w:r><w:commentReference w:id="2"/></w:r><w:r><w:t xml:space="preserve"> है</w:t></w:r></w:p>
<w:p><w:r><w:t xml:space="preserve">दाम </w:t></w:r><w:del w:id="10" {ram}><w:r><w:delText>सौ</w:delText></w:r></w:del><w:ins w:id="11" {ram}><w:r><w:t>हज़ार</w:t></w:r></w:ins>\
<w:r><w:t xml:space="preserve"> रुपये</w:t></w:r></w:p>
<w:p><w:r><w:t xml:space="preserve">यहाँ कुछ </w:t></w:r><w:r><w:rPr><w:b/><w:rPrChange w:id="12" {sita}><w:rPr/></w:rPrChange></w:rPr><w:t>मोटा</w:t></w:r></w:p>
<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange w:id="13" {sita}><w:pPr/></w:pPrChange></w:pPr><w:r><w:t>बीच में</w:t></w:r></w:p>
<w:p><w:pPr><w:rPr><w:ins w:id="14" {ram}/></w:rPr></w:pPr><w:ins w:id="15" {ram}><w:r><w:t>नया पैराग्राफ़</w:t></w:r></w:ins></w:p>
<w:p><w:r><w:t>आख़िर</w:t></w:r></w:p>""".format(ram='w:author="राम" w:date="2026-01-05T10:30:00Z"', sita='w:author="सीता" w:date="2026-01-06T09:15:00Z"')
COMMENT = """<w:comment w:id="{id}" w:author="{name}" w:date="{date}" w:initials="{name[0]}"><w:p w14:paraId="{paragraph}"><w:r><w:t>{text}</w:t></w:r></w:p></w:comment>"""


def reviewed(path):
    """Comments with an answer, one of them done, and recorded changes of each kind by two people."""
    document = Document()
    document.add_comment(document.add_paragraph("-").runs, text="-") # the library makes the part and all that belongs to it
    parts = parts_of(document)
    text = parts["word/document.xml"].decode()
    parts["word/document.xml"] = re.sub(r"<w:p>.*</w:p>", lambda _: SENTENCES, text, count=1, flags=re.S).encode()
    comments = parts["word/comments.xml"].decode()
    all_of_them = "".join(COMMENT.format(id=i, name=name, date=date, paragraph=f"0000000{i + 1}", text=words) for i, (name, date, words) in enumerate((
        ("राम", "2026-01-05T10:30:00Z", "क्या यह ठीक है?"), ("सीता", "2026-01-06T09:15:00Z", "हाँ, ठीक है"), ("सीता", "2026-01-06T09:20:00Z", "यह हो गया"))))
    w14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
    head = re.search(r"<w:comments [^>]*>", comments)[0]
    if "xmlns:w14=" not in head:
        head = head[:-1] + f" {w14}>"
    parts["word/comments.xml"] = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>{head}{all_of_them}</w:comments>'.encode()
    parts["word/commentsExtended.xml"] = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="00000001" w15:done="0"/>\
<w15:commentEx w15:paraId="00000002" w15:paraIdParent="00000001" w15:done="0"/><w15:commentEx w15:paraId="00000003" w15:done="1"/></w15:commentsEx>""".encode()
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(b"</Types>", b'<Override PartName="/word/commentsExtended.xml" \
ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/></Types>')
    rels = "word/_rels/document.xml.rels"
    parts[rels] = parts[rels].replace(b"</Relationships>", b'<Relationship Id="rId900" \
Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/></Relationships>')
    write(parts, path)


# A sentence that has moved down, a table with a new row, one that has gone and another width, and a word in the header.
MOVED = """\
<w:p><w:r><w:t>सूची</w:t></w:r></w:p>
<w:p><w:r><w:t xml:space="preserve">पहले। </w:t></w:r><w:moveFromRangeStart w:id="20" w:name="move1" {ram}/><w:moveFrom w:id="21" {ram}><w:r><w:t>चला वाक्य।</w:t></w:r></w:moveFrom>\
<w:moveFromRangeEnd w:id="20"/></w:p>
<w:p><w:r><w:t xml:space="preserve">बाद में। </w:t></w:r><w:moveToRangeStart w:id="22" w:name="move1" {ram}/><w:moveTo w:id="23" {ram}><w:r><w:t>चला वाक्य।</w:t></w:r></w:moveTo>\
<w:moveToRangeEnd w:id="22"/></w:p>
<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/><w:tblPrChange w:id="24" {ram}><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr></w:tblPrChange></w:tblPr>\
<w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>चाय</w:t></w:r></w:p></w:tc></w:tr>
<w:tr><w:trPr><w:ins w:id="25" {ram}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr><w:p><w:ins w:id="26" {ram}><w:r><w:t>दूध</w:t></w:r></w:ins></w:p></w:tc></w:tr>
<w:tr><w:trPr><w:del w:id="27" {ram}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr><w:p><w:del w:id="28" {ram}><w:r><w:delText>चीनी</w:delText></w:r></w:del></w:p></w:tc></w:tr>
</w:tbl>
<w:p><w:r><w:t>अंत</w:t></w:r></w:p>"""


def moved(path):
    """Recorded changes of the rarer kinds."""
    by = 'w:author="राम" w:date="2026-01-05T10:30:00Z"'
    document = Document()
    document.add_paragraph("-")
    document.sections[0].header.paragraphs[0].add_run("शीर्षक ")
    parts = parts_of(document)
    text = parts["word/document.xml"].decode()
    parts["word/document.xml"] = re.sub(r"<w:p>.*</w:p>", lambda _: MOVED.format(ram=by), text, count=1, flags=re.S).encode()
    header = next(name for name in parts if name.startswith("word/header"))
    parts[header] = parts[header].replace(b"</w:p>", f'<w:ins w:id="29" {by}><w:r><w:t>मसौदा</w:t></w:r></w:ins></w:p>'.encode(), 1)
    write(parts, path)


def two_versions(first, second):
    """A text of three lines, and what somebody else has made of it: a word is another one, one is bold, and a line and a picture are new."""
    document = Document()
    for text in "योजना", "पहली पंक्ति में एक बात है", "आख़िर":
        document.add_paragraph(text)
    document.save(first)
    document.paragraphs[1].text = "पहली पंक्ति में दूसरी बात "
    document.paragraphs[1].add_run("है").bold = True
    last = document.paragraphs[2]
    last.insert_paragraph_before("नई पंक्ति")
    last.insert_paragraph_before().add_run().add_picture(io.BytesIO(PICTURE), width=Inches(0.5))
    document.core_properties.last_modified_by = "मोहन"
    document.core_properties.modified = datetime.datetime(2026, 2, 3, 8, 0)
    document.save(second)


def details(folder):
    """A chart in light from a corner, whose title has space around its second line, in percent of the height of the
    letters. In the document there is also a word in such light."""
    data = CategoryChartData()
    data.categories = "दिल्ली", "पटना"
    data.add_series("बिक्री", (3, 5))
    deck = Presentation()
    chart = deck.slides.add_slide(deck.slide_layouts[5]).shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, 914400, 1828800, 6858000, 3657600, data).chart
    text = chart.chart_title.text_frame
    text.text = "बिक्री\n2026"
    text.paragraphs[1]._p.get_or_add_pPr().append(parse_xml(f'<a:spcBef {nsdecls("a")}><a:spcPct val="50000"/></a:spcBef>'))
    text.paragraphs[1]._p.pPr.append(parse_xml(f'<a:spcAft {nsdecls("a")}><a:spcPct val="25000"/></a:spcAft>'))
    light = FROM_CORNER.format("a", "", '<a:srgbClr val="FFD54F"/>', '<a:srgbClr val="0B6E4F"/>', '<a:tileRect r="-100000" b="-100000"/>')
    chart._chartSpace.chart.addnext(parse_xml(f'<c:spPr {nsdecls("c", "a")}>{light}</c:spPr>'))
    deck.save(folder / "details.pptx")

    look = re.sub(rb"<c:externalData.*?</c:externalData>", b"", chart.part.blob, flags=re.DOTALL)
    document = Document()
    put_chart(document, Part(PackURI("/word/charts/chart1.xml"), chart.part.content_type, look, document.part.package))
    run = document.add_paragraph().add_run("रोशनी")
    light = FROM_CORNER.format("w14", "w14:", '<w14:srgbClr w14:val="FFD54F"/>', '<w14:srgbClr w14:val="0B6E4F"/>', "").replace(' flip="none" rotWithShape="1"', "")
    run._r.get_or_add_rPr().append(parse_xml(f'<w14:textFill xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">{light}</w14:textFill>'))
    document.save(folder / "details.docx")

    book = openpyxl.Workbook()
    book.active.add_chart(BarChart(), "B2")
    parts = parts_of(book)
    parts["xl/charts/chart1.xml"] = look
    write(parts, folder / "details.xlsx")


# Data of other programs inside a file, "custom XML". The first has everything that a careless program changes, the
# second is in two bytes a letter, as Excel writes its queries, and the third belongs to a field of the document.
CUSTOM = (
    """<?xml version="1.0" encoding="utf-8"?>
<!-- बिक्री -->
<d:data xmlns:d="urn:example:data" d:note='"एक" &amp; दो'>  पहले <d:b/> बाद में &lt;&#32;&gt; <![CDATA[<खुला>]]>
</d:data>
""".encode(),
    '\ufeff<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">AAAAAA==</DataMashup>'.encode("utf-16-le"),
    '<form xmlns="urn:example:form"><name>राम &amp; श्याम</name><city>दिल्ली</city></form>'.encode(),
)
FIELD = """<w:p><w:sdt><w:sdtPr><w:id w:val="7"/><w:dataBinding w:prefixMappings="xmlns:f='urn:example:form'" \
w:xpath="/f:form[1]/f:name[1]" w:storeItemID="{00000000-0000-4000-8000-000000000013}"/><w:text/></w:sdtPr>\
<w:sdtContent><w:r><w:t>राम &amp; श्याम</w:t></w:r></w:sdtContent></w:sdt></w:p>"""


def custom_data(source, path):
    main = {".docx": "word/document.xml", ".xlsx": "xl/workbook.xml", ".pptx": "ppt/presentation.xml"}[source.suffix]
    folder, name = main.split("/")
    kind = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml"
    numbers = range(11, 11 + len(CUSTOM))
    added = {
        f"{folder}/_rels/{name}.rels": ("</Relationships>", "".join(
            f'<Relationship Id="rIdData{n}" Type="{kind}" Target="../customXml/item{n}.xml"/>' for n in numbers)),
        "[Content_Types].xml": ("</Types>", "".join(
            f'<Override PartName="/customXml/itemProps{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>'
            for n in numbers)),
        "word/document.xml": ("<w:sectPr", FIELD),
    }
    with zipfile.ZipFile(source) as archive, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as copy:
        for item in archive.infolist():
            data = archive.read(item)
            if item.filename in added:
                place, more = added[item.filename]
                before, after = data.decode().rsplit(place, 1)
                data = before + more + place + after
            copy.writestr(item, data)
        for n, data in zip(numbers, CUSTOM):
            copy.writestr(f"customXml/item{n}.xml", data)
            copy.writestr(f"customXml/itemProps{n}.xml", '<?xml version="1.0" encoding="UTF-8" standalone="no"?>'
                          f'<ds:datastoreItem ds:itemID="{{00000000-0000-4000-8000-0000000000{n}}}" '
                          'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>')
            copy.writestr(f"customXml/_rels/item{n}.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                          f'<Relationship Id="rId1" Type="{kind}Props" Target="itemProps{n}.xml"/></Relationships>')


# What only Office itself knows. The marks of the last check of the spelling belong to the old text.
SETTINGS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <w:zoom w:percent="100"/>
  <w:removePersonalInformation/>
  <w:bordersDoNotSurroundHeader/>
  <w:proofState w:spelling="clean" w:grammar="clean"/>
  <w:defaultTabStop w:val="720"/>
  <w:characterSpacingControl w:val="compressPunctuation"/>
  <w:compat>
    <w:adjustLineHeightInTable/>
    <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
    <w:compatSetting w:name="useWord2013TrackBottomHyphenation" w:uri="http://schemas.microsoft.com/office/word" w:val="0"/>
  </w:compat>
  <w:docVars><w:docVar w:name="ग्राहक" w:val="राम &gt; श्याम"/></w:docVars>
  <m:mathPr><m:mathFont m:val="Cambria Math"/></m:mathPr>
  <w:themeFontLang w:val="en-US" w:bidi="hi-IN"/>
  <w:doNotAutoCompressPictures/>
  <w:decimalSymbol w:val="."/>
  <w:listSeparator w:val=","/>
</w:settings>"""


# The first slide is in one section and the second in another, and there is a show with only the second.
SHOWS = """<p:custShowLst><p:custShow name="ग्राहक के लिए" id="0"><p:sldLst><p:sld r:id="rId8"/></p:sldLst></p:custShow></p:custShowLst>"""
SECTIONS_AND_GUIDES = """<p:extLst>
  <p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
    <p14:section name="शुरुआत" id="{6A4B7E2C-0B1D-4C55-9D5E-3F1D1F0A0001}"><p14:sldIdLst><p14:sldId id="256"/></p14:sldIdLst></p14:section>
    <p14:section name="हिसाब &amp; काम" id="{6A4B7E2C-0B1D-4C55-9D5E-3F1D1F0A0002}"><p14:sldIdLst><p14:sldId id="257"/></p14:sldIdLst></p14:section>
  </p14:sectionLst></p:ext>
  <p:ext uri="{EFAFB233-063F-42B5-8137-9DF3F51BA10A}"><p15:sldGuideLst xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main">
    <p15:guide id="1" orient="horz" pos="2160"><p15:clr><a:srgbClr val="A4A3A4"/></p15:clr></p15:guide>
  </p15:sldGuideLst></p:ext>
</p:extLst>"""

PRINTED_AND_COLOURS = b'<p:prnPr prnWhat="handouts3"/><p:clrMru><a:srgbClr val="FF9933"/></p:clrMru>'


def settings(source, path):
    with zipfile.ZipFile(source) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    if "word/settings.xml" in parts:
        parts["word/settings.xml"] = SETTINGS.encode()
    if "xl/workbook.xml" in parts:
        parts["xl/workbook.xml"] = parts["xl/workbook.xml"].replace(b"<workbookPr/>", b'<workbookPr filterPrivacy="1" autoCompressPictures="0"/>')
    if "ppt/presentation.xml" in parts:
        xml = parts["ppt/presentation.xml"].decode()
        xml = xml.replace("<p:defaultTextStyle>", SHOWS + "<p:defaultTextStyle>").replace("</p:presentation>", SECTIONS_AND_GUIDES + "</p:presentation>")
        parts["ppt/presentation.xml"] = xml.encode()
        parts["ppt/presProps.xml"] = parts["ppt/presProps.xml"].replace(b"<p:extLst>", PRINTED_AND_COLOURS + b"<p:extLst>")
    write(parts, path)


# ---- what Word and Excel write in ways that few files need ----

BETWEEN = '<w:commentRangeStart {0} w:id="1"/>', '<w:commentRangeEnd {0} w:id="1"/>'
SCANNED = """<w:customXml {0} w:element="page"><w:customXmlPr/><w:p><w:r><w:t xml:space="preserve">कागज़ से </w:t></w:r>\
<w:customXml w:element="word"><w:r><w:t>पढ़ा हुआ</w:t></w:r></w:customXml></w:p></w:customXml>"""
WITH_READING = """<w:p {0}><w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/><w:hpsRaise w:val="18"/>\
<w:hpsBaseText w:val="21"/><w:lid w:val="ja-JP"/></w:rubyPr><w:rt><w:r><w:t>かんじ</w:t></w:r></w:rt><w:rubyBase><w:r>\
<w:t>漢字</w:t></w:r></w:rubyBase></w:ruby></w:r></w:p>"""
LINES = """<w:tblPr {0}><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="double" w:sz="4" w:space="0" w:color="C00000"/>\
<w:bottom w:val="thinThickSmallGap" w:sz="24" w:space="0" w:color="auto"/><w:insideH w:val="dotted" w:sz="4" w:space="0" \
w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr>"""
FIELD = '<w:fldSimple {0} w:instr=" FILENAME \\* MERGEFORMAT "><w:r><w:rPr><w:b/></w:rPr><w:t>हिसाब.docx</w:t></w:r></w:fldSimple>'
CHOICE = """<w:sdt {0}><w:sdtPr><w:alias w:val="गिनती"/><w:id w:val="7"/><w:dropDownList><w:listItem w:displayText="दो" w:value="2"/>\
<w:listItem w:displayText="चार" w:value="4"/></w:dropDownList></w:sdtPr><w:sdtContent/></w:sdt>"""
# In a part of its own that is written from right to left: a line of letters with a glow and more, on a page with a grid.
EFFECTS = """<w:p {0} xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:pPr><w:snapToGrid w:val="0"/><w:sectPr>\
<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" \
w:gutter="0"/><w:bidi/><w:docGrid w:type="linesAndChars" w:linePitch="312" w:charSpace="-2048"/></w:sectPr></w:pPr><w:r><w:rPr>\
<w:snapToGrid w:val="0"/><w:w w:val="80"/><w:kern w:val="28"/>\
<w14:glow w14:rad="63500"><w14:schemeClr w14:val="accent1"><w14:alpha w14:val="60000"/></w14:schemeClr></w14:glow>\
<w14:shadow w14:blurRad="50800" w14:dist="38100" w14:dir="2700000" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl">\
<w14:srgbClr w14:val="000000"><w14:alpha w14:val="60000"/></w14:srgbClr></w14:shadow>\
<w14:reflection w14:blurRad="6350" w14:stA="55000" w14:stPos="0" w14:endA="300" w14:endPos="45500" w14:dist="0" w14:dir="5400000" \
w14:fadeDir="5400012" w14:sx="100000" w14:sy="-100000" w14:kx="0" w14:ky="0" w14:algn="bl"/>\
<w14:scene3d><w14:camera w14:prst="orthographicFront"/><w14:lightRig w14:rig="threePt" w14:dir="t"><w14:rot w14:lat="0" w14:lon="0" \
w14:rev="1200000"/></w14:lightRig></w14:scene3d><w14:props3d w14:extrusionH="57150" w14:contourW="0" w14:prstMaterial="softEdge">\
<w14:bevelT w14:w="25400" w14:h="38100" w14:prst="circle"/></w14:props3d><w14:numForm w14:val="oldStyle"/>\
<w14:numSpacing w14:val="tabular"/><w14:cntxtAlts/></w:rPr><w:t>चमक वाले अक्षर</w:t></w:r></w:p>"""
EDGE = '<w:{0} w:val="{1}" w:sz="{2}" w:space="{3}" w:color="auto"{4}/>'


DEPTH = """<a:scene3d {0}><a:camera prst="perspectiveLeft"><a:rot lat="0" lon="1800000" rev="0"/></a:camera>\
<a:lightRig rig="threePt" dir="t"/></a:scene3d>""", """<a:sp3d {0} extrusionH="57150" prstMaterial="metal">\
<a:bevelT w="38100" h="25400" prst="angle"/><a:extrusionClr><a:srgbClr val="0B6E4F"/></a:extrusionClr></a:sp3d>"""
SHADOW = """<a:effectLst {0}><a:outerShdw blurRad="50800" dist="38100" dir="2700000" algn="tl"><a:srgbClr val="112233">\
<a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>"""
DIAGONAL = '<a:{1} {0} w="25400"><a:solidFill><a:srgbClr val="CC0000"/></a:solidFill><a:prstDash val="dash"/></a:{1}>'
NEXT = (
    '<p:transition {0} spd="med" advTm="4000"><p:dissolve/></p:transition>',
    '<p:transition {0} spd="slow"><p:blinds dir="vert"/></p:transition>',
    """<mc:AlternateContent {0} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">\
<mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">\
<p:transition spd="slow" p14:dur="4000"><p14:vortex dir="r"/></p:transition></mc:Choice>\
<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>""",
    '<p:transition {0} spd="fast"><p:wipe dir="r"/></p:transition>',
)


def rare_slides(path):
    """Letters with a shadow and more, a shape and a text with depth, a group with a shadow, a table from right to left with
    a cell crossed out, and slides that follow each other in ways that the engine does not know."""
    ns = nsdecls("a")
    deck = Presentation()
    for follows in NEXT:
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide._element.clrMapOvr.addnext(parse_xml(follows.format(nsdecls("p"))))
    shapes = deck.slides[0].shapes
    box = shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "छाया वाले अक्षर"
    look = run._r.get_or_add_rPr()
    for name, value in ("kern", "1200"), ("noProof", "1"), ("normalizeH", "1"):
        look.set(name, value)
    look.append(parse_xml(SHADOW.format(ns)))
    look.append(parse_xml(f'<a:uFill {ns}><a:solidFill><a:srgbClr val="CC0000"/></a:solidFill></a:uFill>'))
    look.append(parse_xml(f'<a:sym {ns} typeface="Wingdings"/>'))
    line = box.text_frame.paragraphs[0]._p.get_or_add_pPr()
    for name, value in ("fontAlgn", "ctr"), ("hangingPunct", "0"), ("eaLnBrk", "0"), ("latinLnBrk", "1"):
        line.set(name, value)
    for depth in DEPTH:
        box.text_frame._txBody.bodyPr.append(parse_xml(depth.format(ns)))
    shape = shapes.add_shape(1, Inches(1), Inches(3), Inches(1), Inches(1))
    for depth in DEPTH:
        shape._element.spPr.append(parse_xml(depth.format(ns)))
    group = shapes.add_group_shape([shapes.add_shape(1, Inches(place), Inches(3), Inches(1), Inches(1)) for place in (3, 5)])
    group._element.grpSpPr.append(parse_xml(SHADOW.format(ns)))
    table = shapes.add_table(2, 2, Inches(1), Inches(5), Inches(4), Inches(1)).table
    table._tbl.tblPr.set("rtl", "1")
    for cell, text in zip(table.iter_cells(), "एक दो तीन चार".split()):
        cell.text = text
    crossed = table.cell(1, 1)._tc.get_or_add_tcPr()
    for way in "lnTlToBr", "lnBlToTr":
        crossed.append(parse_xml(DIAGONAL.format(ns, way)))
    deck.save(path)


def rare(folder):
    """A header in three parts as Word itself offers it, text in tags of other programs, a word with its reading above it,
    a field with the name of the file, a comment that belongs to no words and one that begins and ends between paragraphs,
    letters with a glow and more, many kinds of lines, and a table that runs from right to left and has a list to choose
    from around a cell. And a sheet whose dates are written as such, and with rows for the top of every page."""
    document = Document()
    ns = nsdecls("w")
    header = document.sections[0].header.paragraphs[0] # its style is for a wider page
    for text, end in ("बाएँ", "center"), ("बीच में", "right"), ("दाएँ", None):
        run = header.add_run(text)
        if end:
            run._r.append(parse_xml(f'<w:ptab {ns} w:relativeTo="margin" w:alignment="{end}" w:leader="none"/>'))
    body = document.element.body

    def add(piece):
        body.insert(len(body) - 1, parse_xml(piece))
    add(SCANNED.format(ns))
    add(WITH_READING.format(ns))
    document.add_paragraph("फ़ाइल का नाम: ")._p.append(parse_xml(FIELD.format(ns)))
    noted = document.add_paragraph("यहाँ टिप्पणी है")
    document.add_comment(noted.runs, text="बिना शब्दों की", author="राम", initials="र")
    for mark in noted._p.xpath("w:commentRangeStart | w:commentRangeEnd"):
        mark.getparent().remove(mark)
    first, last = document.add_paragraph("पहला"), document.add_paragraph("दूसरा")
    document.add_comment([*first.runs, *last.runs], text="दो पैराग्राफ़ की", author="राम", initials="र")
    for mark in body.xpath("//w:commentRangeStart | //w:commentRangeEnd"):
        mark.getparent().remove(mark)
    first._p.addprevious(parse_xml(BETWEEN[0].format(ns)))
    last._p.addnext(parse_xml(BETWEEN[1].format(ns)))
    lines = "".join(EDGE.format(side, kind, 6, 1, "") for side, kind in (("top", "dashed"), ("bottom", "double")))
    document.add_paragraph("लाइनों के बीच")._p.get_or_add_pPr().append(parse_xml(f"<w:pBdr {ns}>{lines}</w:pBdr>"))
    add(EFFECTS.format(ns))
    table = document.add_table(2, 2)
    table._tbl.replace(table._tbl.tblPr, parse_xml(LINES.format(ns).replace("<w:tblW ", "<w:bidiVisual/><w:tblW ")))
    for cell, text in zip((cell for row in table.rows for cell in row.cells), "एक दो तीन चार".split()):
        cell.text = text
    look = table.cell(1, 1)._tc.get_or_add_tcPr()
    for piece in f'<w:tcBorders {ns}>{EDGE.format("bottom", "wave", 6, 0, "")}</w:tcBorders>', f"<w:tcFitText {ns}/>", f"<w:hideMark {ns}/>":
        look.append(parse_xml(piece))
    cell, choice = table.cell(0, 1)._tc, parse_xml(CHOICE.format(ns))
    cell.addprevious(choice)
    choice[-1].append(cell)
    page = "".join(EDGE.format(side, "apples", 12, 24, ' w:shadow="1"') for side in ("top", "left", "bottom", "right"))
    body.sectPr.find(qn("w:pgMar")).addnext(parse_xml(f'<w:pgBorders {ns} w:offsetFrom="page">{page}</w:pgBorders>'))
    document.save(folder / "rare.docx")

    book = openpyxl.Workbook(iso_dates=True)
    page = book.active
    page.append(["दिन", "समय"])
    page.append([datetime.date(2026, 12, 25), datetime.datetime(2026, 12, 25, 18, 0)])
    page.print_title_rows = "1:1"
    page.print_title_cols = "A:B"
    book.save(folder / "rare.xlsx")
    rare_slides(folder / "rare.pptx")


def strange(source, path):
    """The same document, but its picture is in a format of phones, HEIF. Only the beginning of one: nobody here can read it."""
    heif = b"\0\0\0\x18ftypheic\0\0\0\0mif1heic" + bytes(range(256)) * 4
    with zipfile.ZipFile(source) as archive, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as copy:
        for item in archive.infolist():
            copy.writestr(item, heif if "/media/" in item.filename else archive.read(item))


def zip64(source, path):
    """The same parts in the 64-bit form of zip that Java programs (Apache POI) write for any size."""
    body, directory = b"", b""
    with zipfile.ZipFile(source) as archive:
        entries = [(item.filename.encode(), archive.read(item)) for item in archive.infolist()]
    for name, data in entries:
        packer = zlib.compressobj(wbits=-15)
        packed = packer.compress(data) + packer.flush()
        fixed = struct.pack("<HHHHI", 0x0808, 8, 0, 0x21, zlib.crc32(data))
        directory += (b"PK\x01\x02" + struct.pack("<HH", 45, 45) + fixed + struct.pack("<II", 0xFFFFFFFF, 0xFFFFFFFF)
                      + struct.pack("<HHHHHII", len(name), 28, 0, 0, 0, 0, 0xFFFFFFFF) + name
                      + struct.pack("<HHQQQ", 1, 24, len(data), len(packed), len(body)))
        body += (b"PK\x03\x04" + struct.pack("<H", 45) + fixed + struct.pack("<II", 0xFFFFFFFF, 0xFFFFFFFF)
                 + struct.pack("<HH", len(name), 20) + name + struct.pack("<HHQQ", 1, 16, len(data), len(packed)) + packed
                 + b"PK\x07\x08" + struct.pack("<IQQ", zlib.crc32(data), len(packed), len(data)))
    end = len(body) + len(directory)
    Path(path).write_bytes(
        body + directory
        + b"PK\x06\x06" + struct.pack("<QHHIIQQQQ", 44, 45, 45, 0, 0, len(entries), len(entries), len(directory), len(body))
        + b"PK\x06\x07" + struct.pack("<IQI", 0, end, 1)
        + b"PK\x05\x06" + struct.pack("<HHHHIIH", 0, 0, 0xFFFF, 0xFFFF, 0xFFFFFFFF, 0xFFFFFFFF, 0))


def lists(path):
    """People on two sheets, for a letter to all of them."""
    book = openpyxl.Workbook()
    book.active.title = "ग्राहक"
    for row in ("नाम", "शहर"), ("राम कुमार", "पटना"), ("गीता देवी", "गया"):
        book.active.append(row)
    for row in ("दुकान", "मोबाइल"), ("शर्मा स्टोर", "9800000000"):
        (book["सप्लायर"] if "सप्लायर" in book.sheetnames else book.create_sheet("सप्लायर")).append(row)
    book.save(path)


COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def talk(path):
    """Four slides: a title, a list, one that is left out of the show with two shapes, and an end. Two have notes, two have comments."""
    deck = Presentation()
    title, words, only_title = deck.slide_layouts[0], deck.slide_layouts[1], deck.slide_layouts[5]
    first = deck.slides.add_slide(title)
    first.shapes.title.text, first.placeholders[1].text = "दुकान की बिक्री", "मार्च 2026"
    first.notes_slide.notes_text_frame.text = "पहले नमस्ते कहें।"
    second = deck.slides.add_slide(words)
    second.shapes.title.text, second.placeholders[1].text = "क्या बिका", "चाय\nदूध\nचीनी"
    second.notes_slide.notes_text_frame.text = "धीरे बोलें।\nदूध का उदाहरण दें।"
    third = deck.slides.add_slide(only_title)
    third.shapes.title.text = "कहाँ"
    for shape, name, left, colour in (MSO_SHAPE.RECTANGLE, "डिब्बा", 1, "C81E1E"), (MSO_SHAPE.OVAL, "गोला", 5, "1E963C"):
        drawn = third.shapes.add_shape(shape, Inches(left), Inches(3), Inches(3), Inches(2))
        drawn.name = name
        drawn.fill.solid()
        drawn.fill.fore_color.rgb = RGBColor.from_string(colour)
    third._element.set("show", "0")
    deck.slides.add_slide(only_title).shapes.title.text = "धन्यवाद"
    parts = parts_of(deck)
    main = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    parts["ppt/commentAuthors.xml"] = (f'{head}<p:cmAuthorLst {main}><p:cmAuthor id="0" name="राम" initials="र" lastIdx="2" clrIdx="0"/>'
                                       '<p:cmAuthor id="1" name="गीता" initials="ग" lastIdx="1" clrIdx="1"/></p:cmAuthorLst>').encode()
    said = {1: [(0, 1, "यह तारीख़ सही है?", 100, 200), (1, 1, "अप्रैल का भी जोड़ें", 2000, 900)], 2: [(0, 2, "दाम भी लिखें", 600, 300)]}
    kinds = '<Override PartName="/ppt/commentAuthors.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml"/>'
    link = lambda kind, target: f'<Relationship Id="rId99" Type="{COMMENTS}/{kind}" Target="{target}"/></Relationships>'.encode()
    for number, comments in said.items():
        name, rels = f"ppt/comments/comment{number}.xml", f"ppt/slides/_rels/slide{number}.xml.rels"
        parts[name] = (f"{head}<p:cmLst {main}>" + "".join(
            f'<p:cm authorId="{by}" dt="2026-03-0{index}T10:30:00.000" idx="{index}"><p:pos x="{x}" y="{y}"/><p:text>{text}</p:text></p:cm>'
            for by, index, text, x, y in comments) + "</p:cmLst>").encode()
        parts[rels] = parts[rels].replace(b"</Relationships>", link("comments", f"../comments/comment{number}.xml"))
        kinds += f'<Override PartName="/{name}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.comments+xml"/>'
    parts["ppt/_rels/presentation.xml.rels"] = parts["ppt/_rels/presentation.xml.rels"].replace(b"</Relationships>", link("commentAuthors", "commentAuthors.xml"))
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(b"</Types>", f"{kinds}</Types>".encode())
    write(parts, path)


SEEN, UNSEEN = "1E963C", "C81E1E"  # everything in the second colour is hidden
A = "http://schemas.openxmlformats.org/drawingml/2006"


def hidden(folder):
    """Drawings that were switched off in the list of all drawings of the page: a shape, a picture, a table and a line on
    a slide, one of the shapes in a group, and a whole group. A sheet has some of them, and a document has one that words
    would have to go around and one that stands between words."""
    def paint(shape, name, colour=UNSEEN):
        shape.name = name
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(colour)
        shape.line.fill.background()
        if colour == UNSEEN:
            hide(shape)
    hide = lambda shape: shape._element.xpath("./*[1]/p:cNvPr")[0].set("hidden", "1")
    deck = Presentation()
    shapes = deck.slides.add_slide(deck.slide_layouts[6]).shapes
    at = lambda *places: [Inches(place) for place in places]
    paint(shapes.add_shape(MSO_SHAPE.RECTANGLE, *at(0.5, 0.5, 2, 1.5)), "दिखता डिब्बा", SEEN)
    paint(shapes.add_shape(MSO_SHAPE.OVAL, *at(4, 0.5, 2, 1.5)), "छिपा गोला")
    image = shapes.add_picture(io.BytesIO(png(40, 30, tuple(bytes.fromhex(UNSEEN)))), *at(7, 0.5, 2, 1.5))
    image.name = "छिपी तस्वीर"
    hide(image)
    table = shapes.add_table(2, 2, *at(0.5, 3, 3, 1))
    table.name = "छिपी टेबल"
    hide(table)
    for cell in table.table.iter_cells():
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor.from_string(UNSEEN)
    line = shapes.add_connector(1, *at(5, 3, 8, 4))
    line.name = "छिपी लाइन"
    line.line.width, line.line.color.rgb = Inches(0.1), RGBColor.from_string(UNSEEN)
    hide(line)
    group = shapes.add_group_shape()
    group.name = "समूह"
    paint(group.shapes.add_shape(MSO_SHAPE.RECTANGLE, *at(0.5, 5, 2, 1.5)), "समूह में दिखता", SEEN)
    paint(group.shapes.add_shape(MSO_SHAPE.RECTANGLE, *at(3, 5, 1, 1.5)), "समूह में छिपा")
    group = shapes.add_group_shape()
    group.name = "छिपा समूह"
    hide(group)
    paint(group.shapes.add_shape(MSO_SHAPE.RECTANGLE, *at(6, 5, 2, 1.5)), "छिपे समूह में")
    group.shapes[0]._element.xpath("./*[1]/p:cNvPr")[0].attrib.pop("hidden")
    deck.save(folder / "hidden.pptx")

    emu = lambda inches: int(inches * 914400)
    fill = lambda colour: f'<a:solidFill><a:srgbClr val="{colour}"/></a:solidFill><a:ln><a:noFill/></a:ln>'
    place = lambda left, top, width, height, tag="xfrm", more="": f'<a:{tag}><a:off x="{emu(left)}" y="{emu(top)}"/><a:ext cx="{emu(width)}" cy="{emu(height)}"/>{more}</a:{tag}>'
    whole = lambda left, top, width, height: place(left, top, width, height, more=f'<a:chOff x="{emu(left)}" y="{emu(top)}"/><a:chExt cx="{emu(width)}" cy="{emu(height)}"/>')
    look = lambda colour, *places: f'{place(*places)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{fill(colour)}'
    off = lambda is_hidden: ' hidden="1"' if is_hidden else ""

    book = openpyxl.Workbook()
    book.active["A1"] = "चाय"
    book.active.add_image(Image(io.BytesIO(png(10, 10, (0, 0, 0)))), "B2")  # makes the parts that belong to a drawing
    numbers = iter(range(2, 100))
    names = lambda name, is_hidden: f'<xdr:cNvPr id="{next(numbers)}" name="{name}"{off(is_hidden)}/>'
    shape = lambda name, colour, is_hidden, *places: (
        f'<xdr:sp macro="" textlink=""><xdr:nvSpPr>{names(name, is_hidden)}<xdr:cNvSpPr/></xdr:nvSpPr>'
        f'<xdr:spPr>{look(colour, *places)}</xdr:spPr></xdr:sp>')
    group = lambda name, is_hidden, places, inside: (
        f'<xdr:grpSp><xdr:nvGrpSpPr>{names(name, is_hidden)}<xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>'
        f'<xdr:grpSpPr>{whole(*places)}</xdr:grpSpPr>{inside}</xdr:grpSp>')
    anchor = lambda left, top, width, height, inside: (
        f'<xdr:absoluteAnchor><xdr:pos x="{emu(left)}" y="{emu(top)}"/><xdr:ext cx="{emu(width)}" cy="{emu(height)}"/>{inside}<xdr:clientData/></xdr:absoluteAnchor>')
    parts = parts_of(book)
    parts["xl/drawings/drawing1.xml"] = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="{A}/spreadsheetDrawing" xmlns:a="{A}/main">'
        + anchor(0.3, 0.5, 1, 1, shape("दिखता डिब्बा", SEEN, False, 0.3, 0.5, 1, 1))
        + anchor(1.6, 0.5, 1, 1, shape("छिपा डिब्बा", UNSEEN, True, 1.6, 0.5, 1, 1))
        + anchor(0.3, 2, 2.3, 1, group("समूह", False, (0.3, 2, 2.3, 1), shape("समूह में दिखता", SEEN, False, 0.3, 2, 1, 1) + shape("समूह में छिपा", UNSEEN, True, 1.6, 2, 1, 1)))
        + anchor(0.3, 3.5, 1, 1, group("छिपा समूह", True, (0.3, 3.5, 1, 1), shape("छिपे समूह में", UNSEEN, False, 0.3, 3.5, 1, 1)))
        + anchor(0.3, 90, 1, 1, shape("दूर छिपा", UNSEEN, True, 0.3, 90, 1, 1))
        + "</xdr:wsDr>").encode()
    write(parts, folder / "hidden.xlsx")

    word_place = f'xmlns:wp="{A}/wordprocessingDrawing" xmlns:a="{A}/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"'
    word_shape = lambda colour, places, inside="": f'{inside}<wps:cNvSpPr/><wps:spPr>{look(colour, *places)}</wps:spPr><wps:bodyPr/>'
    graphic = lambda kind, inside: f'<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/{kind}">{inside}</a:graphicData></a:graphic>'
    numbers = iter(range(1, 100))

    def floating(name, is_hidden, left, top, width, height, wrap, drawing):
        return (f'<wp:anchor {word_place} distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="{next(numbers)}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
                f'<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>{emu(left)}</wp:posOffset></wp:positionH>'
                f'<wp:positionV relativeFrom="margin"><wp:posOffset>{emu(top)}</wp:posOffset></wp:positionV><wp:extent cx="{emu(width)}" cy="{emu(height)}"/>'
                f'{wrap}<wp:docPr id="{next(numbers)}" name="{name}"{off(is_hidden)}/><wp:cNvGraphicFramePr/>{drawing}</wp:anchor>')

    document = Document()
    first = document.add_paragraph("पहले")
    draw = lambda xml: first.add_run()._r.append(parse_xml(f'<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{xml}</w:drawing>'))
    alone = lambda colour, *size: graphic("wordprocessingShape", f"<wps:wsp>{word_shape(colour, (0, 0, *size))}</wps:wsp>")
    draw(floating("दिखता डिब्बा", False, 0, 3, 2, 1, "<wp:wrapNone/>", alone(SEEN, 2, 1)))
    draw(floating("छिपा डिब्बा", True, 0, 0, 6, 2, "<wp:wrapTopAndBottom/>", alone(UNSEEN, 6, 2)))
    draw(f'<wp:inline {word_place} distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{emu(2)}" cy="{emu(2)}"/>'
         f'<wp:docPr id="{next(numbers)}" name="पंक्ति में छिपा" hidden="1"/><wp:cNvGraphicFramePr/>{alone(UNSEEN, 2, 2)}</wp:inline>')
    child = lambda name, colour, is_hidden, *places: f'<wps:wsp>{word_shape(colour, places, f"""<wps:cNvPr id="{next(numbers)}" name="{name}"{off(is_hidden)}/>""")}</wps:wsp>'
    draw(floating("समूह", False, 0, 5, 5, 1, "<wp:wrapNone/>", graphic("wordprocessingGroup",
         f'<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr>{whole(0, 0, 5, 1)}</wpg:grpSpPr>{child("समूह में दिखता", SEEN, False, 0, 0, 2, 1)}{child("समूह में छिपा", UNSEEN, True, 2.5, 0, 1, 1)}'
         f'<wpg:grpSp><wpg:cNvPr id="{next(numbers)}" name="समूह में छिपा समूह" hidden="1"/><wpg:cNvGrpSpPr/><wpg:grpSpPr>{whole(4, 0, 1, 1)}</wpg:grpSpPr>{child("छिपे समूह में", UNSEEN, False, 4, 0, 1, 1)}</wpg:grpSp></wpg:wgp>')))
    first.add_run("बाद में")
    document.save(folder / "hidden.docx")


def pdfs(path, locked, guarded):
    """Six pages: contents, links to a place in the file and out of it, a page across, and one without text. The same with the password 1234."""
    from pypdf import PdfReader, PdfWriter
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.pdfgen.canvas import Canvas
    canvas = Canvas(str(path), pagesize=A4, invariant=1)
    canvas.setTitle("मासिक रिपोर्ट"), canvas.setAuthor("आशा वर्मा"), canvas.setSubject("Birds"), canvas.setKeywords("river, birds"), canvas.setCreator("make_fixtures.py")
    width, height = A4
    chapters = {1: ("Start", 0), 2: ("Birds of the river", 0), 3: ("A page across", 1), 5: ("The end", 0)}
    lines = {1: ["This report has six pages."], 2: ["The kingfisher sits by the water.", "It waits for a small fish.", "Then it dives."], 3: ["Wide tables fit here."],
             4: ["Nothing about birds."], 5: ["A Kingfisher again, and one more kingfisher."]}
    for page in range(1, 7):
        wide = page == 3
        canvas.setPageSize(landscape(A4) if wide else A4)
        top = (width if wide else height) - 90
        if page in chapters:
            title, level = chapters[page]
            canvas.bookmarkPage(f"p{page}", fit="XYZ", left=0, top=top + 40)
            canvas.addOutlineEntry(title, f"p{page}", level=level)
            canvas.setFont("Helvetica-Bold", 26)
            canvas.drawString(72, top, title)
        canvas.setFont("Helvetica", 18)
        for i, line in enumerate(lines.get(page, [])):
            canvas.drawString(72, top - 50 - 40 * i, line)
        if page == 1:
            canvas.drawString(72, top - 120, "Go to the end")
            canvas.linkRect("", "p5", (72, top - 126, 200, top - 100), relative=0, Border="[0 0 0]")
            canvas.drawString(72, top - 200, "www.example.com")
            canvas.linkURL("https://www.example.com/birds", (72, top - 206, 220, top - 180), relative=0)
        if page == 6:
            canvas.rect(72, 200, 300, 300, fill=1)
        canvas.showPage()
    canvas.save()
    # guarded: anybody may open it, but only who knows the password is meant to change it
    for file, words in ((locked, ("1234",)), (guarded, ("", "owner"))):
        writer = PdfWriter(clone_from=PdfReader(path))
        writer.encrypt(*words, algorithm="AES-256")
        writer.write(file)


def value(thing):
    """A part of a PDF. "/Name" is a name, other texts are texts."""
    from pypdf.generic import ArrayObject, BooleanObject, DictionaryObject, FloatObject, NameObject, NumberObject, TextStringObject
    if isinstance(thing, dict):
        return DictionaryObject({NameObject(key): value(one) for key, one in thing.items()})
    if isinstance(thing, (list, tuple)):
        return ArrayObject(value(one) for one in thing)
    if isinstance(thing, float):
        return FloatObject(thing)
    if isinstance(thing, bool):
        return BooleanObject(thing)
    if type(thing) is int:
        return NumberObject(thing)
    if type(thing) is str:
        return NameObject(thing) if thing.startswith("/") else TextStringObject(thing)
    return thing


def form_pdf(path):
    """Two pages to fill in, the second one lying on its side, with every kind of field and with scripts as other programs write them."""
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import ArrayObject, DecodedStreamObject, NameObject, NumberObject, TextStringObject
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen.canvas import Canvas
    canvas = Canvas(str(path), pagesize=A4, invariant=1)
    canvas.setFont("Helvetica", 12)
    canvas.drawString(72, 790, "Application")
    canvas.rect(72, 60, 451, 700)
    canvas.showPage()
    canvas.drawString(72, 790, "Remarks")
    canvas.showPage()
    canvas.save()
    writer = PdfWriter(clone_from=PdfReader(path))
    first, second = writer.pages
    second[NameObject("/Rotate")] = NumberObject(90)
    roots, counting = [], []

    def stream(content, wide, high):
        one = DecodedStreamObject()
        one.set_data(content.encode())
        one.update(value({"/Type": "/XObject", "/Subtype": "/Form", "/BBox": [0.0, 0.0, float(wide), float(high)]}))
        return writer._add_object(one)

    def widget(page, box, **more):
        one = writer._add_object(value({"/Type": "/Annot", "/Subtype": "/Widget", "/Rect": [float(side) for side in box], "/F": 4, "/P": page.indirect_reference, **{f"/{key}": thing for key, thing in more.items()}}))
        page.setdefault(NameObject("/Annots"), ArrayObject()).append(one)
        return one

    def scripts(**given):
        return {f"/{when}": {"/S": "/JavaScript", "/JS": TextStringObject(script)} for when, script in given.items()}

    def field(name, box, page=first, flags=0, label="", run=None, **more):
        one = widget(page, box, T=name, Ff=flags, **({"TU": label} if label else {}), **({"AA": scripts(**run)} if run else {}), **more)
        roots.append(one)
        if run and "C" in run:
            counting.append(one)
        return one

    look, signs = TextStringObject("/Helv 12 Tf 0 g"), TextStringObject("/ZaDb 0 Tf 0 g")

    def text(name, box, **more):
        return field(name, box, FT="/Tx", DA=look, **more)

    def number(places, sign="", **more):
        numbers = f'({places}, 0, 0, 0, "{sign}", true);'
        return {"K": f"AFNumber_Keystroke{numbers}", "F": f"AFNumber_Format{numbers}", **more}

    text("name", (200, 720, 400, 742), label="पूरा नाम", flags=2)
    text("pin", (200, 690, 300, 712), label="पिन कोड", MaxLen=6)
    text("address", (200, 630, 400, 682), label="पता", flags=1 << 12)
    text("bill.amount", (200, 600, 300, 622), label="रक़म", run=number(2, "\u20b9 ", V="AFRange_Validate(true, 0, true, 100000);"))
    text("bill.fee", (310, 600, 400, 622), label="छूट", run=number(2))
    text("bill.total", (410, 600, 510, 622), label="कुल", flags=1, run=number(2, "\u20b9 ", C='AFSimple_Calculate("SUM", new Array ("bill.amount", "bill.fee"));'))
    text("count", (200, 570, 300, 592), label="कितने", run=number(0))
    text("product", (310, 570, 400, 592), flags=1, run={"C": '/** BVCALC bill.amount * count EVCALC **/\nvar a = this.getField("bill.amount").value;\nif (a > 0) { event.value = a * this.getField("count").value; } else event.value = "";'})
    text("odd", (410, 570, 510, 592), flags=1, V="?", run={"C": 'event.value = util.printd("yyyy", new Date()) + this.getField("count").value;'})
    text("tax", (200, 540, 300, 562), label="टैक्स", run={"K": "AFPercent_Keystroke(0, 0);", "F": "AFPercent_Format(0, 0);"})
    text("born", (310, 540, 400, 562), label="जन्म की तारीख़", run={"K": 'AFDate_KeystrokeEx("dd/mm/yyyy");', "F": 'AFDate_FormatEx("dd/mm/yyyy");'})
    text("office", (410, 540, 510, 562), flags=1, V="No. 7")

    def boxes(size=14):
        return {"/N": {"/Yes": stream("0 0 1 rg 2 2 10 10 re f", size, size), "/Off": stream("", size, size)}}

    field("agree", (200, 510, 214, 524), FT="/Btn", label="मंज़ूर है", V="/Off", AS="/Off", AP=boxes(), MK={"/BC": [0.0], "/CA": "4"}, DA=signs)
    paid = writer._add_object(value({"/T": "paid", "/FT": "/Btn", "/Ff": 1 << 15 | 1 << 14, "/V": "/cash", "/Kids": []}))
    for i, way in enumerate(("cash", "card", "upi")):
        one = widget(first, (240 + 30 * i, 510, 254 + 30 * i, 524), Parent=paid, AS=f"/{way}" if not i else "/Off", MK={"/BC": [0.0], "/CA": "l"}, DA=signs,
                     AP={"/N": {f"/{way}": stream("0 0 1 rg 4 4 6 6 re f", 14, 14), "/Off": stream("", 14, 14)}})
        paid.get_object()["/Kids"].append(one)
    roots.append(paid)
    field("state", (200, 480, 300, 502), FT="/Ch", label="राज्य", flags=1 << 17, DA=look, Opt=[["BR", "Bihar"], ["DL", "दिल्ली"], ["KL", "Kerala"]])
    field("town", (310, 480, 400, 502), FT="/Ch", label="शहर", flags=1 << 17 | 1 << 18, DA=look, Opt=["Patna", "Kochi"])
    field("tongues", (200, 410, 300, 472), FT="/Ch", label="भाषाएँ", flags=1 << 21, DA=look, Opt=["Hindi", "English", "Tamil"], V=["Hindi"], I=[0])
    twice = writer._add_object(value({"/T": "twice", "/FT": "/Tx", "/DA": look, "/Kids": []}))
    for left in 310, 410:
        twice.get_object()["/Kids"].append(widget(first, (left, 450, left + 90, 472), Parent=twice))
    roots.append(twice)
    field("signature", (200, 340, 400, 390), FT="/Sig", label="साइन")
    field("again", (420, 350, 500, 380), FT="/Btn", flags=1 << 16, MK={"/CA": "Reset", "/BG": [0.8]}, DA=look, A={"/S": "/ResetForm"})
    text("remark", (300, 200, 340, 500), page=second, label="टिप्पणी", MK={"/R": 90})
    font = {name: writer._add_object(value({"/Type": "/Font", "/Subtype": "/Type1", "/BaseFont": base})) for name, base in (("/Helv", "/Helvetica"), ("/ZaDb", "/ZapfDingbats"))}
    writer._root_object[NameObject("/AcroForm")] = value({"/Fields": roots, "/CO": counting, "/DA": look, "/DR": {"/Font": font}})
    writer.write(path)


def marked_pdf(source, path):
    """Two pages of pages.pdf with all kinds of marks as other programs make them, the second one lying on its side. Not every answer has its dates."""
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import ArrayObject, DecodedStreamObject, NameObject, NumberObject
    writer = PdfWriter()
    for page in PdfReader(source).pages[1:4:2]:
        page.pop("/Annots", None)
        writer.add_page(page)
    first, second = writer.pages
    second[NameObject("/Rotate")] = NumberObject(90)

    def stream(content, box, **more):
        one = DecodedStreamObject()
        one.set_data(content.encode())
        one.update(value({"/Type": "/XObject", "/Subtype": "/Form", "/BBox": box, **more}))
        return writer._add_object(one)

    def mark(page, kind, box, look="", **more):
        one = {"/Type": "/Annot", "/Subtype": kind, "/Rect": [float(side) for side in box], "/F": 4, "/P": page.indirect_reference, "/M": "D:20260105103000Z", **{f"/{key}": thing for key, thing in more.items()}}
        if look:
            one["/AP"] = {"/N": stream(look, one["/Rect"])}
        reference = writer._add_object(value(one))
        page.setdefault(NameObject("/Annots"), ArrayObject()).append(reference)
        return reference

    asha = {"T": "आशा"}
    light = mark(first, "/Highlight", (72, 695, 340, 720), "1 1 0 rg 72 695 268 25 re f", C=[1.0, 1.0, 0.0], CA=0.4, QuadPoints=[72.0, 720.0, 340.0, 720.0, 72.0, 695.0, 340.0, 695.0], Contents="कौन सी चिड़िया?", NM="light", **asha)
    popup = mark(first, "/Popup", (400, 600, 580, 700), Parent=light, Open=False)
    light.get_object()[NameObject("/Popup")] = popup
    mark(first, "/Text", (72, 695, 92, 715), IRT=light, RT="/R", T="Ravi", Contents="A kingfisher.", CreationDate="D:20260105110000Z", NM="answer")
    undated = mark(first, "/Text", (72, 695, 92, 715), IRT=light, Contents="नीली वाली?", NM="undated", **asha).get_object()
    del undated["/M"]
    mark(first, "/Text", (72, 695, 92, 715), IRT=light, T="Ravi", StateModel="Review", State="Accepted", Contents="Accepted set by Ravi", NM="state", F=30)
    mark(first, "/Text", (500, 740, 520, 760), Name="/Note", C=[0.0, 0.5, 1.0], T="Ravi", Contents="Check the river.", NM="note")
    file = DecodedStreamObject()
    file.set_data(b"feathers")
    file.update(value({"/Type": "/EmbeddedFile"}))
    mark(first, "/FileAttachment", (500, 700, 520, 720), "0 0 1 rg 500 700 20 20 re f", T="Ravi", Contents="feathers.txt", FS=writer._add_object(value({"/Type": "/Filespec", "/F": "feathers.txt", "/EF": {"/F": writer._add_object(file)}})))
    square = mark(first, "/Square", (100, 300, 200, 400), "0 0.6 0 RG 3 w 102 302 96 96 re S", C=[0.0, 0.6, 0.0], BS={"/W": 3}, NM="square", **asha)
    mark(first, "/Text", (100, 380, 120, 400), IRT=square, T="Ravi", Contents="Why?", CreationDate="D:20260105", NM="why")
    mark(first, "/Ink", (300, 300, 400, 340), "1 0 0 RG 2 w 302 302 m 398 338 l S", C=[1.0, 0.0, 0.0], BS={"/W": 2}, InkList=[[302.0, 302.0, 398.0, 338.0]], NM="ink", **asha)
    mark(first, "/Link", (72, 200, 200, 220), Border=[0, 0, 0], A={"/S": "/URI", "/URI": "https://www.example.com/fish"})
    font = writer._add_object(value({"/Type": "/Font", "/Subtype": "/Type1", "/BaseFont": "/Helvetica"}))
    field = mark(first, "/Widget", (72, 150, 272, 175), FT="/Tx", T="name", V="Asha", DA="/Helv 12 Tf 0 g")
    field.get_object()[NameObject("/AP")] = value({"/N": stream("/Tx BMC BT /Helv 12 Tf 74 158 Td (Asha) Tj ET EMC", [72.0, 150.0, 272.0, 175.0], **{"/Resources": {"/Font": {"/Helv": font}}})})
    writer._root_object[NameObject("/AcroForm")] = value({"/Fields": [field], "/DA": "/Helv 12 Tf 0 g", "/DR": {"/Font": {"/Helv": font}}})
    mark(second, "/Underline", (72, 695, 240, 720), "1 0 0 RG 1 w 72 698 m 240 698 l S", C=[1.0, 0.0, 0.0], QuadPoints=[72.0, 720.0, 240.0, 720.0, 72.0, 695.0, 240.0, 695.0], NM="under", **asha)
    writer.write(path)


if __name__ == "__main__":
    folder = Path(sys.argv[1])
    pdfs(folder / "pages.pdf", folder / "locked.pdf", folder / "guarded.pdf")
    marked_pdf(folder / "pages.pdf", folder / "marked.pdf")
    form_pdf(folder / "form.pdf")
    word(folder / "sample.docx")
    sheet(folder / "sample.xlsx")
    slides(folder / "sample.pptx")
    zip64(folder / "sample.xlsx", folder / "zip64.xlsx")
    strange(folder / "sample.docx", folder / "strange-picture.docx")
    web_page(folder / "web-page.docx")
    simpler_word(folder / "simpler.docx")
    simpler_sheet(folder / "simpler.xlsx")
    simpler_slides(folder / "simpler.pptx")
    new_charts(folder / "new-charts.xlsx")
    chart_with_a_book(folder / "chart.docx")
    reviewed(folder / "reviewed.docx")
    moved(folder / "moved.docx")
    two_versions(folder / "first.docx", folder / "second.docx")
    details(folder)
    hidden(folder)
    lists(folder / "lists.xlsx")
    talk(folder / "talk.pptx")
    rare(folder)
    for kind, with_pictures in ("docx", pictures_in_word), ("xlsx", pictures_in_sheet), ("pptx", pictures_on_slide):
        with_drawings(with_pictures(), folder / f"drawings.{kind}")
        without_pictures(with_pictures(), folder / f"missing-pictures.{kind}")
        custom_data(folder / f"sample.{kind}", folder / f"custom-data.{kind}")
        settings(folder / f"sample.{kind}", folder / f"settings.{kind}")
