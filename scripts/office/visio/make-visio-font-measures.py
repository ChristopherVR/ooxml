"""Writes src/core/text/font-metrics/visio-font-measures.generated.ts: where Visio 16 puts the
baseline of a font when a line mixes fonts, and its superscript and subscript.

    python scripts/office/visio/make-visio-font-measures.py cases <directory>
    pwsh scripts/office/visio/record-visio-text-lines.ps1 -Cases <directory>/cases.json -OutputDirectory <directory>
    python scripts/office/visio/make-visio-font-measures.py table <directory>
    python scripts/office/visio/make-visio-font-measures.py lines

`lines` writes visio-line-measures.generated.ts next to it: where Visio draws the lines under, over and
through letters, and vertical text. It needs no recording: the numbers are the published `post` and `OS/2`
metrics, by the rules checked in `text-decorations-native.md` and `vertical-text-native.md`.

`cases` lists two pages per installed family of FAMILIES: a letter,
the letter raised and lowered at 100 pt, and a paragraph mark in Calibri; and a Japanese letter without
`Char.AsianFont`. `table` reads the heights, positions and fonts of what Visio exports. The numbers are the published `OS/2` metrics of the fonts, read
with fontTools: a font lies with `sTypoAscender / (sTypoAscender + |sTypoDescender|)` of its size
above the baseline and the rest below, and a raised or lowered letter has its `ySuperscript*` and
`ySubscript*` values, but in some fonts (Calibri, Cambria, most Asian ones) two thirds of the size,
0.3 up and 0.14 down, which only the recording tells. A family Visio does not lay out by these numbers
is left out. The recording is of the regular faces; those of bold and italic ones follow the same rule
(checked in Arial, Times New Roman, Courier New and Ebrima). Which font stands in for a missing
Japanese letter is Windows' choice for the serif or sans serif font asked for: it was recorded on Windows 11 with
its English language set. Needs fontTools and PyMuPDF. Only output is measured; no outlines are read or written.
"""
import json
import os
import sys

from fontTools.pens.boundsPen import BoundsPen
from fontTools.ttLib import TTCollection, TTFont

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..')
METRICS = os.path.join(ROOT, 'src', 'core', 'text', 'font-metrics')
TARGET = os.path.join(METRICS, 'visio-font-measures.generated.ts')
LINES_TARGET = os.path.join(METRICS, 'visio-line-measures.generated.ts')
FONTS = os.path.join(os.environ.get('WINDIR', r'C:\Windows'), 'Fonts')
FACES = {'bold': 'b', 'italic': 'i', 'bold italic': 'bi'}
DEFAULT = (667, 300, 667, 140)
# The text fonts of Windows and Office and the free ones that stand in for them. The table is loaded in
# every worker that opens a drawing, so it has the common ones only.
FAMILIES = '''
arial;arial black;arial narrow;arial rounded mt bold;bahnschrift;baskerville old face;bell mt
bodoni mt;book antiqua;bookman old style;brush script mt;caladea;calibri;calibri light
californian fb;calisto mt;cambria;candara;carlito;cascadia code;cascadia mono;century
century gothic;century schoolbook;comic sans ms;consolas;constantia;cooper black
copperplate gothic bold;copperplate gothic light;corbel;corbel light;courier new;dejavu sans
dejavu serif;ebrima;franklin gothic book;franklin gothic demi;franklin gothic demi cond
franklin gothic heavy;franklin gothic medium;franklin gothic medium cond;garamond;georgia
gill sans mt;gill sans mt condensed;goudy old style;high tower text;impact;leelawadee
leelawadee ui;liberation mono;liberation sans;liberation sans narrow;liberation serif
lucida bright;lucida console;lucida fax;lucida sans;lucida sans typewriter;lucida sans unicode
malgun gothic;malgun gothic semilight;microsoft jhenghei;microsoft jhenghei light
microsoft jhenghei ui;microsoft jhenghei ui light;microsoft sans serif;microsoft yahei
microsoft yahei light;microsoft yahei ui;microsoft yahei ui light;mingliu-extb;mingliu_hkscs-extb
monotype corsiva;ms gothic;ms pgothic;ms reference sans serif;ms ui gothic;nirmala ui;noto sans
noto serif;nsimsun;palatino linotype;papyrus;perpetua;pmingliu-extb;rockwell;rockwell condensed
segoe print;segoe script;segoe ui;segoe ui black;segoe ui emoji;segoe ui light;segoe ui semibold
segoe ui semilight;segoe ui symbol;simsun;simsun-extb;sylfaen;symbol;tahoma;times new roman
trebuchet ms;tw cen mt;tw cen mt condensed;verdana;wingdings;wingdings 2;wingdings 3;yu gothic
yu gothic light;yu gothic medium;yu gothic ui;yu gothic ui light;yu gothic ui semibold
yu gothic ui semilight
'''
FAMILIES = set(FAMILIES.strip().replace('\n', ';').split(';'))
MARGINS = ['LeftMargin', 'RightMargin', 'TopMargin', 'BottomMargin']


HEAD = '''
/**
 * What Visio 16 takes from a font besides its advances, in thousandths of the font size: how much
 * of the size is above the baseline (the rest is below it), then the rise of superscript, the drop of
 * subscript and the size of both. Without a size it is 650; without any of the three they are what
 * Visio uses in place of the font's own: 300, 140 and 667. Each row is `<numbers>:<families>`; `|b`,
 * `|i` and `|bi` after a family mark a bold or italic face whose share is not the regular one. `~`
 * before a family says that Yu Gothic, not MS Gothic, stands in for the Japanese and Chinese letters it
 * lacks.
 *
 * These are not the ascents and descents of `office-font-metrics.generated.ts`, which are the
 * Windows ones: Visio goes by the typographic ones, scaled to the size.
 *
 * GENERATED by `scripts/office/visio/make-visio-font-measures.py`: do not edit by hand.
 *
 * @module text/font-metrics/visio-font-measures.generated
 */
export const VISIO_FONT_MEASURES: readonly string[] = [
'''

LINES_HEAD = '''
/**
 * Where Visio 16 draws the lines of a font's letters, in thousandths of the font size: how far the
 * middle of an underline is below the baseline and its thickness, how far the middle of a
 * strikethrough is above it and its thickness, how far the middle of an overline is above it (it is as
 * thick as the underline). For vertical text: how far the baseline of its turned letters is beside the
 * middle of the line, and how far the baseline is that its lines go by; and for a font with vertical
 * metrics, how far the left edge of an upright ideograph is beside the middle of the line, how far its
 * baseline is below the top of its cell, and the height of that cell.
 * Each row is `<numbers>:<families>`; `|b`, `|i` and `|bi` after a family mark a face with numbers of its own.
 *
 * GENERATED by `scripts/office/visio/make-visio-font-measures.py lines`: do not edit by hand.
 *
 * @module text/font-metrics/visio-line-measures.generated
 */
export const VISIO_LINE_MEASURES: readonly string[] = [
'''


def installed_faces():
    """The family, face ('' for regular) and opened font of every installed face of FAMILIES."""
    for name in sorted(os.listdir(FONTS)):
        if not name.lower().endswith(('.ttf', '.otf', '.ttc')):
            continue
        path = os.path.join(FONTS, name)
        collection = name.lower().endswith('.ttc')
        for font in TTCollection(path, lazy=True).fonts if collection else [TTFont(path, lazy=True)]:
            family = (font['name'].getDebugName(1) or '').strip()
            face = FACES.get((font['name'].getDebugName(2) or '').strip().lower(), '')
            if family.lower() not in FAMILIES or 'OS/2' not in font:
                continue
            if font['OS/2'].sTypoAscender + abs(font['OS/2'].sTypoDescender) > 0:
                yield family, face, font


def families():
    """Each known family's faces, as (ascent, script) in thousandths of the size."""
    found = {}
    for family, face, font in installed_faces():
        os2 = font['OS/2']
        up, down = os2.sTypoAscender, abs(os2.sTypoDescender)
        em = font['head'].unitsPerEm / 1000
        script = (
            os2.ySuperscriptYSize,
            os2.ySuperscriptYOffset,
            os2.ySubscriptYSize,
            os2.ySubscriptYOffset,
        )
        measures = (round(1000 * up / (up + down)), tuple(round(v / em) for v in script))
        found.setdefault(family, {}).setdefault(face, measures)
    return {family: faces for family, faces in sorted(found.items()) if '' in faces}


def cases(directory):
    pages = []
    for index, family in enumerate(families()):
        font = {'Font': 'FONT("%s")' % family}
        chars = [
            {'begin': at, 'end': at + 1, 'size': 100, 'cells': {**font, 'Pos': str(at)}}
            for at in range(3)
        ]
        cells = {**{margin: '0' for margin in MARGINS}, 'VerticalAlign': '0', 'Para.HorzAlign': '0'}
        cells.update({'Char.Size': '100 pt', 'Char.Font': 'FONT("Calibri")'})
        pages.append(
            {'id': 'f%d' % index, 'text': 'HHH', 'width': 8, 'height': 3, 'cells': cells}
            | {'chars': chars, 'paragraphs': []}
        )
        cells = {'Char.Size': '100 pt', 'Char.Font': font['Font']}
        pages.append(
            {'id': 'a%d' % index, 'text': '\u3042', 'width': 8, 'height': 3, 'cells': cells}
            | {'chars': [], 'paragraphs': []}
        )
    os.makedirs(directory, exist_ok=True)
    json.dump(pages, open(os.path.join(directory, 'cases.json'), 'w', encoding='utf-8'))
    print(len(pages), 'pages')


def recorded(directory):
    """Per page, the text height and the (font, size, baseline) of each visible letter."""
    import fitz

    extents = json.load(open(os.path.join(directory, 'extents.json'), encoding='utf-8-sig'))
    document = fitz.open(os.path.join(directory, 'native.pdf'))
    for page, extent in zip(document, extents):
        letters = [
            (span['font'], span['size'], char['origin'][1])
            for block in page.get_text('rawdict')['blocks']
            for line in block.get('lines', [])
            for span in line['spans']
            for char in span['chars']
            if char['c'].strip()
        ]
        yield extent['textHeight'], letters


def table(directory):
    groups, left_out = {}, []
    faces = families()
    pages = list(recorded(directory))
    for index, (family, measures) in enumerate(faces.items()):
        (height, letters), (_, asian) = pages[2 * index : 2 * index + 2]
        mark = '~' if 'YuGothic' in asian[0][0] and 'Yu Gothic' not in family else ''
        ascent, script = measures['']
        expected = 0.12 * (max(750, ascent) + max(250, 1000 - ascent))
        substituted = letters and 'Calibri' in letters[0][0] and 'Calibri' not in family
        if len(letters) != 3 or substituted or abs(expected - height) > 0.15:
            left_out.append(family)
            continue
        base = letters[0][2]
        native = (letters[1][1], base - letters[1][2], letters[2][1], letters[2][2] - base)
        close = lambda values: all(abs(10 * a - b) < 4 for a, b in zip(native, values))
        plain = close(DEFAULT)
        if not plain and not close(script):
            left_out.append(family)
            continue
        for face, (share, own) in measures.items():
            # The raised and lowered letters of the faces differ by a few thousandths at most.
            if face and abs(share - ascent) < 2:
                continue
            size, rise, low, drop = own
            assert abs(size - low) < 2, family
            entry = (share,) if plain else (share, rise, drop) + (() if size == 650 else (size,))
            name = family.lower() + '|' + face if face else mark + family.lower()
            groups.setdefault(entry, []).append(name)
    print('left out:', ', '.join(left_out))
    rows = '\n'.join(
        "\t'%s:%s'," % (' '.join(map(str, key)), ','.join(sorted(names)))
        for key, names in sorted(groups.items())
    )
    with open(TARGET, 'w', encoding='utf-8', newline='\n') as out:
        out.write(HEAD.lstrip('\n') + rows + '\n];\n')
    print(sum(map(len, groups.values())), 'faces in', len(groups), 'groups')


def lines():
    found = {}
    for family, face, font in installed_faces():
        os2, post = font['OS/2'], font['post']
        em = font['head'].unitsPerEm / 1000
        up, down = os2.sTypoAscender, abs(os2.sTypoDescender)
        thickness = post.underlineThickness
        # Letters are turned about the middle of their Windows ascent and descent, moved by what
        # scaling the typographic ones to the size does to the ascent.
        rest = up * (1000 * em / (up + down) - 1)
        beside = (os2.usWinAscent - os2.usWinDescent) / 2 - rest * (2 if rest > 0 else -0.5)
        numbers = (
            -post.underlinePosition,
            thickness,
            os2.yStrikeoutPosition - os2.yStrikeoutSize / 2,
            os2.yStrikeoutSize,
            os2.usWinAscent - thickness,
            beside,
            1000 * em * (up / (up + down) - 0.5),
        )
        ideograph = 'vmtx' in font and font.getBestCmap().get(ord('\u65e5'))
        if ideograph:
            height, bearing = font['vmtx'][ideograph]
            pen = BoundsPen(font.getGlyphSet())
            font.getGlyphSet()[ideograph].draw(pen)
            numbers += (beside + down, pen.bounds[3] + bearing, height)
        found.setdefault(family, {}).setdefault(face, tuple(round(v / em) for v in numbers))
    groups = {}
    for family, faces in sorted(found.items()):
        for face, numbers in faces.items():
            if '' in faces and (not face or numbers != faces['']):
                groups.setdefault(numbers, []).append(family.lower() + ('|' + face if face else ''))
    rows = '\n'.join(
        "\t'%s:%s'," % (' '.join(map(str, key)), ','.join(sorted(names)))
        for key, names in sorted(groups.items())
    )
    with open(LINES_TARGET, 'w', encoding='utf-8', newline='\n') as out:
        out.write(LINES_HEAD.lstrip('\n') + rows + '\n];\n')
    print(sum(map(len, groups.values())), 'faces in', len(groups), 'groups')


if __name__ == '__main__':
    {'cases': cases, 'table': table, 'lines': lines}[sys.argv[1]](*sys.argv[2:])
