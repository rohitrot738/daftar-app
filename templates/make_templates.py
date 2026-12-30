"""Write the app's own blank files: word.docx, cell.xlsx and slide.pptx.

usage: make_templates.py <output folder>
"""
import sys
import zipfile
from pathlib import Path

SCHEMAS = "http://schemas.openxmlformats.org"
RELATIONS = f"{SCHEMAS}/officeDocument/2006/relationships"
TYPES = "application/vnd.openxmlformats-officedocument"
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

FONT, HINDI = "Calibri", "Mangal"


def write(path, parts):
    """parts: name → (content type, xml, [(relation kind, target name), …]). The first part is the main one."""
    def relations(links, base=""):
        steps = len(base.split("/")) - 1
        return f'<Relationships xmlns="{SCHEMAS}/package/2006/relationships">' + "".join(
            f'<Relationship Id="rId{number}" Type="{RELATIONS}/{kind}" Target="{"../" * steps + target if steps else target}"/>'
            for number, (kind, target) in enumerate(links, 1)) + "</Relationships>"

    files = {"[Content_Types].xml": f'<Types xmlns="{SCHEMAS}/package/2006/content-types">'
             '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
             '<Default Extension="xml" ContentType="application/xml"/>'
             + "".join(f'<Override PartName="/{name}" ContentType="{TYPES}.{kind}+xml"/>' for name, (kind, _, _) in parts.items()) + "</Types>",
             "_rels/.rels": relations([("officeDocument", next(iter(parts)))])}
    for name, (_, xml, links) in parts.items():
        files[name] = xml
        if links:
            folder, file = name.rsplit("/", 1)
            files[f"{folder}/_rels/{file}.rels"] = relations(links, f"{folder}/")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, xml in files.items():
            archive.writestr(zipfile.ZipInfo(name), HEAD + xml, zipfile.ZIP_DEFLATED)


def theme():
    colours = {"dk1": "000000", "lt1": "FFFFFF", "dk2": "44546A", "lt2": "E7E6E6", "accent1": "4472C4", "accent2": "ED7D31",
               "accent3": "A5A5A5", "accent4": "FFC000", "accent5": "5B9BD5", "accent6": "70AD47", "hlink": "0563C1", "folHlink": "954F72"}
    fonts = (f'<a:latin typeface="{FONT}"/><a:ea typeface=""/><a:cs typeface="{HINDI}"/><a:font script="Deva" typeface="{HINDI}"/>')
    fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    lines = "".join(f'<a:ln w="{width}" cap="flat" cmpd="sng" algn="ctr">{fill}<a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>'
                    for width in (6350, 12700, 19050))
    return ("theme", f'<a:theme xmlns:a="{SCHEMAS}/drawingml/2006/main" name="Daftar"><a:themeElements><a:clrScheme name="Daftar">'
            + "".join(f'<a:{name}><a:srgbClr val="{value}"/></a:{name}>' for name, value in colours.items())
            + f'</a:clrScheme><a:fontScheme name="Daftar"><a:majorFont>{fonts}</a:majorFont><a:minorFont>{fonts}</a:minorFont></a:fontScheme>'
            f'<a:fmtScheme name="Daftar"><a:fillStyleLst>{fill * 3}</a:fillStyleLst><a:lnStyleLst>{lines}</a:lnStyleLst>'
            f'<a:effectStyleLst>{"<a:effectStyle><a:effectLst/></a:effectStyle>" * 3}</a:effectStyleLst>'
            f'<a:bgFillStyleLst>{fill * 3}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>', [])


# ---- Word ----

WORD = f'xmlns:w="{SCHEMAS}/wordprocessingml/2006/main" xmlns:r="{RELATIONS}"'
# Colours of the theme, so that another theme changes them: what they are now, and how the theme makes them.
BLUE = 'w:val="2F5496" w:themeColor="accent1" w:themeShade="BF"'
DARK = 'w:val="1F3763" w:themeColor="accent1" w:themeShade="7F"'
GREY = 'w:val="5A5A5A" w:themeColor="text1" w:themeTint="A5"'
QUOTE = 'w:val="404040" w:themeColor="text1" w:themeTint="BF"'
SLATE = 'w:val="44546A" w:themeColor="text2"'
LINK = 'w:val="0563C1" w:themeColor="hyperlink"'


def fonts(kind):
    """The fonts of the theme. kind: major for headings, minor for the text."""
    return (f'<w:rFonts w:asciiTheme="{kind}HAnsi" w:eastAsiaTheme="{kind}HAnsi" w:hAnsiTheme="{kind}HAnsi" w:cstheme="{kind}Bidi" '
            f'w:ascii="{FONT}" w:eastAsia="{FONT}" w:hAnsi="{FONT}" w:cs="{HINDI}"/>')


def text(size=None, bold=False, italic=False, colour=None, heading=False):
    return ("<w:rPr>" + (fonts("major") if heading else "") + "<w:b/><w:bCs/>" * bold + "<w:i/><w:iCs/>" * italic + (f"<w:color {colour}/>" if colour else "")
            + (f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>' if size else "") + "</w:rPr>")


def style(identity, name, order, paragraph="", run="", kind="paragraph", base="Normal", following="Normal", shown=True):
    return (f'<w:style w:type="{kind}" w:styleId="{identity}"><w:name w:val="{name}"/>'
            + (f'<w:basedOn w:val="{base}"/>' if base else "") + (f'<w:next w:val="{following}"/>' if following else "")
            + f'<w:uiPriority w:val="{order}"/>' + ("<w:qFormat/>" if shown else "")
            + (f"<w:pPr>{paragraph}</w:pPr>" if paragraph else "") + run + "</w:style>")


def word(path):
    lines = "".join(f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>' for side in ("top", "left", "bottom", "right", "insideH", "insideV"))
    cells = ('<w:tblInd w:w="0" w:type="dxa"/>{}<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>'
             '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>')
    page_edge = ('<w:tabs><w:tab w:val="center" w:pos="4513"/><w:tab w:val="right" w:pos="9026"/></w:tabs>'
                 '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>')
    headings = [("240", text(32, colour=BLUE, heading=True)), ("40", text(26, colour=BLUE, heading=True)), ("40", text(24, colour=DARK, heading=True)),
                ("40", text(italic=True, colour=BLUE, heading=True)), ("40", text(colour=BLUE, heading=True)), ("40", text(colour=DARK, heading=True))]
    styles = "".join([
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>',
        '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/></w:style>',
        '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:tblPr>'
        + cells.format("") + '</w:tblPr></w:style>',
        '<w:style w:type="numbering" w:default="1" w:styleId="NoList"><w:name w:val="No List"/><w:uiPriority w:val="99"/></w:style>',
        *(style(f"Heading{level}", f"heading {level}", 9,
                f'<w:keepNext/><w:keepLines/><w:spacing w:before="{before}" w:after="0"/><w:outlineLvl w:val="{level - 1}"/>', run)
          for level, (before, run) in enumerate(headings, 1)),
        style("Title", "Title", 10, '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:contextualSpacing/>', text(56, heading=True)),
        style("Subtitle", "Subtitle", 11, "", text(colour=GREY)),
        style("Quote", "Quote", 29, '<w:spacing w:before="200"/><w:ind w:left="864" w:right="864"/><w:jc w:val="center"/>', text(italic=True, colour=QUOTE)),
        style("ListParagraph", "List Paragraph", 34, '<w:ind w:left="720"/><w:contextualSpacing/>', following=None),
        style("NoSpacing", "No Spacing", 1, '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>', following=None),
        style("Caption", "caption", 35, '<w:spacing w:after="200" w:line="240" w:lineRule="auto"/>', text(18, italic=True, colour=SLATE)),
        style("Header", "header", 99, page_edge, following=None, shown=False),
        style("Footer", "footer", 99, page_edge, following=None, shown=False),
        style("Hyperlink", "Hyperlink", 99, run=f'<w:rPr><w:color {LINK}/><w:u w:val="single"/></w:rPr>', kind="character",
              base="DefaultParagraphFont", following=None, shown=False),
        '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="39"/>'
        '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblPr>'
        + cells.format(f"<w:tblBorders>{lines}</w:tblBorders>") + '</w:tblPr></w:style>'])
    write(path, {
        "word/document.xml": ("wordprocessingml.document.main", f'<w:document {WORD}><w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
                              '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>'
                              '<w:cols w:space="708"/><w:docGrid w:linePitch="360"/></w:sectPr></w:body></w:document>',
                              [("styles", "word/styles.xml"), ("settings", "word/settings.xml"), ("theme", "word/theme/theme1.xml")]),
        "word/styles.xml": ("wordprocessingml.styles", f'<w:styles {WORD}><w:docDefaults><w:rPrDefault><w:rPr>'
                            f'{fonts("minor")}<w:sz w:val="22"/><w:szCs w:val="22"/>'
                            '<w:lang w:val="en-IN" w:eastAsia="en-US" w:bidi="hi-IN"/></w:rPr></w:rPrDefault>'
                            '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
                            f'{styles}</w:styles>', []),
        "word/settings.xml": ("wordprocessingml.settings", f'<w:settings {WORD}><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/>'
                              '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>'
                              '<w:themeFontLang w:val="en-IN" w:bidi="hi-IN"/><w:decimalSymbol w:val="."/><w:listSeparator w:val=","/></w:settings>', []),
        "word/theme/theme1.xml": theme()})


# ---- Excel ----

SHEET = f'xmlns="{SCHEMAS}/spreadsheetml/2006/main"'


def cell(path):
    write(path, {
        "xl/workbook.xml": ("spreadsheetml.sheet.main", f'<workbook {SHEET} xmlns:r="{RELATIONS}"><bookViews><workbookView/></bookViews>'
                            '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
                            [("worksheet", "xl/worksheets/sheet1.xml"), ("styles", "xl/styles.xml"), ("theme", "xl/theme/theme1.xml")]),
        "xl/worksheets/sheet1.xml": ("spreadsheetml.worksheet", f'<worksheet {SHEET}><sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>'
                                     '<sheetFormatPr defaultRowHeight="15"/><sheetData/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
                                     '<pageSetup paperSize="9"/></worksheet>', []),
        "xl/styles.xml": ("spreadsheetml.styles", f'<styleSheet {SHEET}><fonts count="1"><font><sz val="11"/><color theme="1"/><name val="{FONT}"/><family val="2"/>'
                          '<scheme val="minor"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
                          '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
                          '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                          '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
                          '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>', []),
        "xl/theme/theme1.xml": theme()})


# ---- PowerPoint ----

SLIDE = f'xmlns:a="{SCHEMAS}/drawingml/2006/main" xmlns:r="{RELATIONS}" xmlns:p="{SCHEMAS}/presentationml/2006/main"'
FONTS = '<a:latin typeface="+m{0}-lt"/><a:ea typeface="+m{0}-ea"/><a:cs typeface="+m{0}-cs"/>'
SOLID = '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>'


def box(number, name, kind, place=None, body="<a:bodyPr/><a:lstStyle/>", prompt=None):
    """An empty text box. kind: the attributes of p:ph. place: x, y, width, height; without it the parent's place counts."""
    position = '<a:xfrm><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/></a:xfrm>'.format(*place) if place else ""
    content = f'<a:r><a:rPr lang="hi-IN"/><a:t>{prompt}</a:t></a:r>' if prompt else '<a:endParaRPr lang="hi-IN"/>'
    if kind.startswith('type="sldNum"'):
        content = '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="hi-IN"/><a:t>‹#›</a:t></a:fld>'
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{number}" name="{name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph {kind}/></p:nvPr></p:nvSpPr>'
            f'<p:spPr>{position}</p:spPr><p:txBody>{body}<a:p>{content}</a:p></p:txBody></p:sp>')


def shapes(boxes, name="", background=""):
    label = f' name="{name}"' if name else ""
    return (f'<p:cSld{label}>{background}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            + "".join(box(number, *values) for number, values in enumerate(boxes, 2)) + '</p:spTree></p:cSld>')


def slide(path):
    title_prompt, text_prompt = "शीर्षक लिखने के लिए छुएँ", "लिखने के लिए छुएँ"
    left, width, top, height = 838200, 10515600, 1825625, 4351338
    levels = [(228600, 1000, 2800), (685800, 500, 2400), (1143000, 500, 2000), (1600200, 500, 1800), (2057400, 500, 1800)]
    body_style = "".join(f'<a:lvl{level}pPr marL="{margin}" indent="-228600" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">'
                         f'<a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="{before}"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/>'
                         f'<a:defRPr sz="{size}" kern="1200">{SOLID}{FONTS.format("n")}</a:defRPr></a:lvl{level}pPr>'
                         for level, (margin, before, size) in enumerate(levels, 1))
    plain_style = "".join(f'<a:lvl{level}pPr marL="{457200 * (level - 1)}" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">'
                          f'<a:defRPr sz="1800" kern="1200">{SOLID}{FONTS.format("n")}</a:defRPr></a:lvl{level}pPr>' for level in range(1, 10))
    small = '<a:bodyPr anchor="ctr"/><a:lstStyle><a:lvl1pPr algn="{}"><a:defRPr sz="1200"><a:solidFill><a:schemeClr val="tx1"><a:tint val="75000"/></a:schemeClr></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>'
    centred = ('<a:bodyPr{}/><a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="ctr">{}<a:defRPr sz="{}"/></a:lvl1pPr></a:lstStyle>')
    edge = [("Date", 'type="dt" sz="half" idx="10"'), ("Footer", 'type="ftr" sz="quarter" idx="11"'), ("Slide Number", 'type="sldNum" sz="quarter" idx="12"')]
    title = ("Title", 'type="title"', None, "<a:bodyPr/><a:lstStyle/>", title_prompt)

    def content(number, place=None):
        size = ' sz="half"' if place else ""
        return (f"Content {number}", f'{size} idx="{number}"'.strip(), place, "<a:bodyPr/><a:lstStyle/>", text_prompt)

    def words(sizes, bold="", colour="", box="<a:bodyPr/>"):
        """The look of a box for a few words: no signs before the lines, and its own sizes."""
        size = lambda level: sizes[min(level, len(sizes)) - 1]
        return box + "<a:lstStyle>" + "".join(f'<a:lvl{level}pPr marL="{457200 * (level - 1)}" indent="0"><a:buNone/><a:defRPr sz="{size(level)}"{bold}>{colour}</a:defRPr></a:lvl{level}pPr>' for level in range(1, 10)) + "</a:lstStyle>"

    at_bottom, faded = '<a:bodyPr anchor="b"/>', '<a:solidFill><a:schemeClr val="tx1"><a:tint val="75000"/></a:schemeClr></a:solidFill>'
    beside, picture_place, words_place = (839788, 457200, 3932237, 1600200), (5183188, 987425, 6172200, 4873625), (839788, 2057400, 3932237, 3811588)
    small_title = ("Title", 'type="title"', beside, at_bottom + '<a:lstStyle><a:lvl1pPr><a:defRPr sz="3200"/></a:lvl1pPr></a:lstStyle>', title_prompt)
    small_words = ("Text 2", 'type="body" sz="half" idx="2"', words_place, words([1600, 1400, 1200, 1000]), text_prompt)
    large = "<a:bodyPr/><a:lstStyle>" + "".join(f'<a:lvl{level}pPr><a:defRPr sz="{size}"/></a:lvl{level}pPr>' for level, size in enumerate([3200, 2800, 2400, 2000, 2000], 1)) + "</a:lstStyle>"
    heading = lambda number, place: (f"Text {number}", f'type="body" sz="quarter" idx="{number}"', place, words([2400, 2000, 1800, 1600], ' b="1"', box=at_bottom), text_prompt)
    turned = '<a:bodyPr vert="eaVert"/><a:lstStyle/>'

    # The same as in every new file of PowerPoint, in its order and with its names: whoever pastes these slides elsewhere finds the same ones there.
    layouts = [
        ("title", "Title Slide", [
            ("Title", 'type="ctrTitle"', (1524000, 1122363, 9144000, 2387600), centred.format(' anchor="b"', "", 6000), title_prompt),
            ("Subtitle", 'type="subTitle" idx="1"', (1524000, 3602038, 9144000, 1655762), centred.format("", "<a:buNone/>", 2400), text_prompt)]),
        ("obj", "Title and Content", [title, content(1)]),
        ("secHead", "Section Header", [
            ("Title", 'type="title"', (831850, 1709738, width, 2852737), at_bottom + '<a:lstStyle><a:lvl1pPr><a:defRPr sz="6000"/></a:lvl1pPr></a:lstStyle>', title_prompt),
            ("Text 1", 'type="body" idx="1"', (831850, 4589463, width, 1500187), words([2400, 2000, 1800, 1600], colour=faded), text_prompt)]),
        ("twoObj", "Two Content", [title, content(1, (left, top, 5181600, height)), content(2, (6172200, top, 5181600, height))]),
        ("twoTxTwoObj", "Comparison", [
            ("Title", 'type="title"', (839788, 365125, width, 1325563), "<a:bodyPr/><a:lstStyle/>", title_prompt),
            heading(1, (839788, 1681163, 5157787, 823912)), content(2, (839788, 2505075, 5157787, 3684588)),
            heading(3, (6172200, 1681163, 5183188, 823912)), content(4, (6172200, 2505075, 5183188, 3684588))]),
        ("titleOnly", "Title Only", [title]),
        ("blank", "Blank", []),
        ("objTx", "Content with Caption", [small_title, ("Content 1", 'idx="1"', picture_place, large, text_prompt), small_words]),
        ("picTx", "Picture with Caption", [small_title, ("Picture 1", 'type="pic" idx="1"', picture_place, words([3200, 2800, 2400, 2000]), None), small_words]),
        ("vertTx", "Title and Vertical Text", [title, ("Text 1", 'type="body" orient="vert" idx="1"', None, turned, text_prompt)]),
        ("vertTitleAndTx", "Vertical Title and Text", [
            ("Title", 'type="title" orient="vert"', (8724900, 365125, 2628900, 5811838), turned, title_prompt),
            ("Text 1", 'type="body" orient="vert" idx="1"', (left, 365125, 7734300, 5811838), turned, text_prompt)])]

    layout_parts = {f"ppt/slideLayouts/slideLayout{number}.xml": (
        "presentationml.slideLayout", f'<p:sldLayout {SLIDE} type="{kind}" preserve="1">{shapes(boxes + edge, name)}'
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>', [("slideMaster", "ppt/slideMasters/slideMaster1.xml")])
        for number, (kind, name, boxes) in enumerate(layouts, 1)}
    master = shapes([
        ("Title", 'type="title"', (left, 365125, width, 1325563), '<a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="ctr"><a:normAutofit/></a:bodyPr><a:lstStyle/>', title_prompt),
        ("Text", 'type="body" idx="1"', (left, top, width, height), '<a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"><a:normAutofit/></a:bodyPr><a:lstStyle/>', text_prompt),
        ("Date", 'type="dt" sz="half" idx="2"', (left, 6356350, 2743200, 365125), small.format("l")),
        ("Footer", 'type="ftr" sz="quarter" idx="3"', (4038600, 6356350, 4114800, 365125), small.format("ctr")),
        ("Slide Number", 'type="sldNum" sz="quarter" idx="4"', (8610600, 6356350, 2743200, 365125), small.format("r")),
    ], background='<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>')

    first = shapes([("Title", 'type="ctrTitle"'), ("Subtitle", 'type="subTitle" idx="1"')])
    write(path, {
        "ppt/presentation.xml": (
            "presentationml.presentation.main", f'<p:presentation {SLIDE} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            '<p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/>'
            f'<p:defaultTextStyle>{plain_style}</p:defaultTextStyle></p:presentation>',
            [("slideMaster", "ppt/slideMasters/slideMaster1.xml"), ("slide", "ppt/slides/slide1.xml"), ("theme", "ppt/theme/theme1.xml")]),
        "ppt/slideMasters/slideMaster1.xml": (
            "presentationml.slideMaster", f'<p:sldMaster {SLIDE}>{master}'
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
            '<p:sldLayoutIdLst>' + "".join(f'<p:sldLayoutId id="{2147483648 + number}" r:id="rId{number}"/>' for number in range(1, len(layouts) + 1)) + '</p:sldLayoutIdLst>'
            '<p:txStyles><p:titleStyle><a:lvl1pPr algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc>'
            f'<a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/><a:defRPr sz="4400" kern="1200">{SOLID}{FONTS.format("j")}</a:defRPr></a:lvl1pPr></p:titleStyle>'
            f'<p:bodyStyle>{body_style}</p:bodyStyle><p:otherStyle>{plain_style}</p:otherStyle></p:txStyles></p:sldMaster>',
            [("slideLayout", name) for name in layout_parts] + [("theme", "ppt/theme/theme1.xml")]),
        **layout_parts,
        "ppt/slides/slide1.xml": (
            "presentationml.slide", f'<p:sld {SLIDE}>{first}'
            '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>', [("slideLayout", "ppt/slideLayouts/slideLayout1.xml")]),
        "ppt/theme/theme1.xml": theme()})


if __name__ == "__main__":
    folder = Path(sys.argv[1])
    folder.mkdir(parents=True, exist_ok=True)
    word(folder / "word.docx")
    cell(folder / "cell.xlsx")
    slide(folder / "slide.pptx")
