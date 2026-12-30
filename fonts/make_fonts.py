"""Prepare the fonts for the editor engine.

usage: make_fonts.py <folder with .ttf files> <output folder>

The engine finds fonts through AllFonts.js, version 2 of the list that ONLYOFFICE's own
AllFontsGen writes (read in sdkjs by common/libfont/map.js and character.js), and it
expects the first 32 bytes of every font file to be masked.
"""
import base64
import json
import struct
import sys
from pathlib import Path

from fontTools.ttLib import TTFont

# Fonts that Office files ask for and we may not ship, under the free family shown instead.
SHOWN_INSTEAD = {
    "Carlito": ["Calibri"],
    "Caladea": ["Cambria"],
    "STIX Two Math": ["Cambria Math"],
    "Liberation Sans": ["Arial"],
    "Liberation Serif": ["Times New Roman"],
    "Liberation Mono": ["Courier New"],
    "Noto Sans Devanagari": ["Mangal", "Nirmala UI"],
    "Noto Serif Devanagari": ["Aparajita", "Kokila"],
}

# Which family helps out first when a document's font lacks a character.
HELPERS = [
    "Liberation Sans", "Liberation Serif", "Caladea", "Carlito", "Liberation Mono",
    "Noto Sans Devanagari", "Noto Serif Devanagari",
]

STYLES = [(False, False), (False, True), (True, False), (True, True)]  # (bold, italic)
MASK = bytes.fromhex("a066d620149647fa9569b850b0414948")


class Face:
    def __init__(self, path, index):
        font = TTFont(path)
        self.path = path
        self.id = f"{index:03d}"
        self.index = index
        self.family = font["name"].getDebugName(1)
        self.bold = bool(font["head"].macStyle & 1)
        self.italic = bool(font["head"].macStyle & 2)
        self.fixed_width = bool(font["post"].isFixedPitch)
        self.units = font["head"].unitsPerEm
        self.os2 = font["OS/2"]
        self.characters = set(font.getBestCmap())


def number(value):
    return struct.pack("<i", value)


def text(value):
    data = value.encode("utf-8")
    return number(len(data)) + data


def selection_record(face):
    """One entry of the list from which the engine picks a font for a name."""
    os2 = face.os2
    other_names = SHOWN_INSTEAD.get(face.family, [])
    per_mille = lambda value: int(value * 1000 / face.units)
    panose = [getattr(os2.panose, name) for name in (
        "bFamilyType", "bSerifStyle", "bWeight", "bProportion", "bContrast",
        "bStrokeVariation", "bArmStyle", "bLetterForm", "bMidline", "bXHeight")]
    record = b"".join([
        text(face.family),
        number(len(other_names)), *map(text, other_names),
        text(face.id),
        struct.pack("<4i", 0, face.italic, face.bold, face.fixed_width),
        number(len(panose)), bytes(panose),
        struct.pack("<4I", os2.ulUnicodeRange1, os2.ulUnicodeRange2, os2.ulUnicodeRange3, os2.ulUnicodeRange4),
        struct.pack("<2I", getattr(os2, "ulCodePageRange1", 0), getattr(os2, "ulCodePageRange2", 0)),
        struct.pack("<2H", os2.usWeightClass, os2.usWidthClass),
        struct.pack("<2h", os2.sFamilyClass, 1),  # 1 = TrueType
        struct.pack("<6h", *map(per_mille, (
            os2.xAvgCharWidth, os2.sTypoAscender, os2.sTypoDescender, os2.sTypoLineGap,
            getattr(os2, "sxHeight", 0), getattr(os2, "sCapHeight", 0)))),
        struct.pack("<H", os2.fsType),
    ])
    return number(len(record) + 4) + record


def family_info(family, faces):
    """[name, then file index and index inside the file for regular, italic, bold, bold italic]"""
    info = [family]
    for style in STYLES:
        index = next((face.index for face in faces if (face.bold, face.italic) == style), -1)
        info += [index, 0 if index >= 0 else -1]
    return info


def character_ranges(families, faces_of):
    """[first character, last character, family index, ...] for characters a font may lack."""
    owner = {}
    for family in HELPERS + [name for name in families if name not in HELPERS]:
        for character in set.intersection(*(face.characters for face in faces_of[family])):
            owner.setdefault(character, families.index(family))
    ranges = []
    for character in sorted(owner):
        if ranges and ranges[-1][1] == character - 1 and ranges[-1][2] == owner[character]:
            ranges[-1][1] = character
        else:
            ranges.append([character, character, owner[character]])
    return sum(ranges, [])


def main(source, output):
    faces = [Face(path, index) for index, path in enumerate(sorted(Path(source).glob("*.ttf")))]
    families = sorted({face.family for face in faces}, key=str.lower)
    faces_of = {family: [face for face in faces if face.family == family] for family in families}

    output = Path(output)
    output.mkdir(parents=True, exist_ok=True)
    for face in faces:
        data = bytearray(face.path.read_bytes())
        data[:32] = (byte ^ MASK[i % 16] for i, byte in enumerate(data[:32]))
        (output / face.id).write_bytes(data)

    selection = number(len(faces)) + b"".join(map(selection_record, faces))
    values = {
        "__all_fonts_js_version__": 2,
        "__fonts_files": [face.id for face in faces],
        "__fonts_infos": [family_info(family, faces_of[family]) for family in families],
        "__fonts_ranges": character_ranges(families, faces_of),
        "g_fonts_selection_bin": base64.b64encode(selection).decode(),
    }
    lines = [f'window["{name}"] = {json.dumps(value, separators=(",", ":"))};\n' for name, value in values.items()]
    (output / "AllFonts.js").write_text("".join(lines))


if __name__ == "__main__":
    main(*sys.argv[1:])
