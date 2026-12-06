"""Generate src/core/xlsx/layout/row-line-heights.generated.ts.

Excel sizes an automatic row to the font of its cells, family included (issue #738). The input is
the output of `excel-row-heights.ps1`: Excel's own `RowHeight` after `AutoFit` of one cell per
family and size, read through its COM object model at the screen's dpi. Excel lays a font out at a
whole pixel em, so a measurement at `dpi` gives the row in pixels for the pixel em
`size * dpi / 72`; the table keys them by pixel em, which makes measurements at 144 dpi usable at
96 dpi. Rows measured at 96 dpi (`MEASURED_96`, from the issue) are kept as measured where the two
disagree (5 of the 90 cells checked, all by one pixel).

Families whose rows equal Calibri's at every pixel em are left out: they keep Calibri's table.

Rows of pixel em 11 (8 and 8.25 pt) measured at 96 dpi (`MEASURED_96_EM_11`, every face) replace
the ones the input gives.

Bold, italic and bold italic rows are kept as the pixels they add to the regular row of the same
family at the same pixel em, measured at the same dpi, and only for the faces where that differs
somewhere: Excel rows most faces like the regular one, but bold Arial and Times New Roman a pixel
or two apart at many sizes. The difference is added to the regular row the table gives, so a row
kept as measured at 96 dpi keeps that correction in every face.

    python -I src/core/scripts/xlsx/make-row-line-heights.py rows.tsv
"""

import math
import os
import sys

OUT = os.path.join(
    os.path.dirname(__file__), '..', '..', 'xlsx', 'layout', 'row-line-heights.generated.ts'
)
FIRST, LAST = 8, 96  # pixel ems kept: 6 to 72 pt at 96 dpi
STEP_OFFSET = 3  # hinting makes some rows up to 3 px shorter than the one before
FACE_OFFSET = 6  # a face's row can be up to 6 px shorter than the regular one
FACES = {'bold': 'b', 'italic': 'i', 'bold italic': 'bi'}

SIZES_96 = [11, 12, 13, 14, 16, 18, 20, 24, 28, 36]
# Excel 16 at 96 dpi, Rows(n).RowHeight in points after AutoFit (issue #738).
MEASURED_96 = {
    'Calibri': [15, 15.75, 17.25, 18.75, 21, 23.25, 26.25, 31.5, 36, 46.5],
    'Arial': [15, 15.75, 16.5, 18, 20.25, 23.25, 25.5, 30, 34.5, 44.25],
    'Times New Roman': [15, 15.75, 16.5, 18.75, 20.25, 23.25, 26.25, 30.75, 35.25, 45.75],
    'Verdana': [15, 15.75, 16.5, 18, 19.5, 22.5, 24.75, 29.25, 35.25, 45.75],
    'Tahoma': [15, 15.75, 16.5, 18, 19.5, 22.5, 25.5, 30, 34.5, 44.25],
    'Cambria': [15, 15.75, 16.5, 18, 20.25, 22.5, 25.5, 30, 34.5, 45],
    'Segoe UI': [16.5, 17.25, 18.75, 20.25, 25.5, 26.25, 30.75, 37.5, 40.5, 52.5],
    'Courier New': [15, 15.75, 17.25, 18.75, 21, 24, 26.25, 31.5, 36, 46.5],
    'Georgia': [15, 15.75, 16.5, 18, 20.25, 23.25, 25.5, 30, 34.5, 45],
}

# Excel 16 at 96 dpi, Rows(n).RowHeight in points after AutoFit of 8.25 pt text (pixel em 11; 8 pt
# text gives the same rows), by face: regular, bold, italic, bold italic. The measurements at 144 dpi give every family 14 px at
# this pixel em, where Excel at 96 dpi gives 14 to 19 px depending on the family and face; these
# replace them. Calibri's rows come from its own table and are not listed.
EM_11 = 11
MEASURED_96_EM_11 = {
    'Arial': [11.25, 11.25, 11.25, 10.5],
    'Times New Roman': [11.25, 10.5, 11.25, 11.25],
    'Verdana': [10.5, 10.5, 10.5, 10.5],
    'Tahoma': [10.5, 10.5, 10.5, 10.5],
    'Cambria': [10.5, 10.5, 10.5, 10.5],
    'Segoe UI': [10.5, 10.5, 10.5, 10.5],
    'Courier New': [11.25, 11.25, 12, 11.25],
    'Georgia': [11.25, 11.25, 11.25, 11.25],
    'Century Gothic': [13.5, 12.75, 12.75, 12.75],
    'Garamond': [11.25, 11.25, 11.25, 11.25],
    'Trebuchet MS': [13.5, 13.5, 13.5, 13.5],
    'Aptos': [11.25, 11.25, 11.25, 11.25],
    'Aptos Narrow': [11.25, 11.25, 11.25, 11.25],
    'Aptos Display': [11.25, 11.25, 11.25, 11.25],
    'Consolas': [11.25, 11.25, 11.25, 11.25],
    'Lucida Console': [10.5, 10.5, 10.5, 10.5],
    'Comic Sans MS': [12.75, 14.25, 13.5, 12.75],
    'Impact': [13.5, 13.5, 13.5, 13.5],
    'Palatino Linotype': [13.5, 13.5, 12.75, 12.75],
    'Book Antiqua': [12.75, 13.5, 13.5, 12.75],
    'Franklin Gothic Medium': [12.75, 12.75, 12.75, 12.75],
    'Arial Narrow': [12.75, 12.75, 12.75, 12.75],
    'Arial Black': [12.75, 12.75, 12.75, 12.75],
    'Microsoft Sans Serif': [10.5, 10.5, 10.5, 10.5],
    'Lucida Sans Unicode': [12.75, 12.75, 12.75, 12.75],
    'Century': [12.75, 12.75, 12.75, 12.75],
    'Bookman Old Style': [12.75, 11.25, 13.5, 12.75],
}


def read(path):
    """Rows in pixels by face, family and pixel em. Files without a face column are regular."""
    dpi = 96
    rows = {}
    for line in open(path, encoding='utf-8-sig'):
        cells = line.rstrip('\r\n').split('\t')
        if cells[0] == '# dpi':
            dpi = int(cells[1])
            continue
        if cells[0] == 'family' or len(cells) < 3:
            continue
        if len(cells) < 4:
            cells = [cells[0], 'regular', *cells[1:]]
        family, face, size, height = cells[0], cells[1], float(cells[2]), float(cells[3])
        em = size * dpi / 72
        if abs(em - round(em)) > 1e-6:
            continue
        rows.setdefault(face, {}).setdefault(family, {})[round(em)] = round(height * dpi / 72)
    return rows


def face_entries(by_face):
    """One line per family and face whose rows differ from the regular face's."""
    regular = by_face.get('regular', {})
    entries = []
    ems = range(FIRST, LAST + 1)
    for face, code in FACES.items():
        for family in sorted(by_face.get(face, {}), key=str.lower):
            table, base = by_face[face][family], regular.get(family, {})
            if any(em not in table or em not in base for em in ems):
                print(f'skip {family} {face}: missing pixel ems', file=sys.stderr)
                continue
            deltas = [table[em] - base[em] for em in ems]
            if not any(deltas):
                continue
            if min(deltas) < -FACE_OFFSET or max(deltas) > 25 - FACE_OFFSET:
                raise SystemExit(f'{family} {face}: deltas out of range {min(deltas)}..{max(deltas)}')
            while deltas[-1] == 0:
                deltas.pop()
            letters = ''.join(chr(97 + FACE_OFFSET + delta) for delta in deltas)
            entries.append(f'{family.lower()}|{code}|{letters}')
    return entries


def main():
    by_face = {}
    for path in sys.argv[1:]:
        for face, families in read(path).items():
            for family, table in families.items():
                by_face.setdefault(face, {}).setdefault(family, {}).update(table)
    for family, heights in MEASURED_96_EM_11.items():
        for face, points in zip(['regular', *FACES], heights):
            by_face.setdefault(face, {}).setdefault(family, {})[EM_11] = round(points / 0.75)
    faces = face_entries(by_face)
    rows = {family: dict(table) for family, table in by_face.get('regular', {}).items()}
    for family, heights in MEASURED_96.items():
        table = rows.setdefault(family, {})
        for size, points in zip(SIZES_96, heights):
            pixels = round(points / 0.75)
            # Rows at 20 px are the floor of the sheet's default height, not the font's own.
            if pixels > 20:
                table[math.floor(size * 4 / 3 + 0.5)] = pixels
    calibri = [rows['Calibri'][em] for em in range(FIRST, LAST + 1)]
    entries = []
    for family in sorted(rows, key=str.lower):
        table = rows[family]
        if any(em not in table for em in range(FIRST, LAST + 1)):
            print(f'skip {family}: missing pixel ems', file=sys.stderr)
            continue
        pixels = [table[em] for em in range(FIRST, LAST + 1)]
        if pixels == calibri:
            continue
        steps = [b - a for a, b in zip(pixels, pixels[1:])]
        if min(steps) < -STEP_OFFSET or max(steps) > 25 - STEP_OFFSET:
            raise SystemExit(f'{family}: steps out of range {min(steps)}..{max(steps)}')
        letters = ''.join(chr(97 + STEP_OFFSET + step) for step in steps)
        entries.append(f'{family.lower()}|{pixels[0]}|{letters}')
    text = f"""/**
 * Excel's automatic row heights at 96 dpi for font families whose rows differ from Calibri's,
 * by the whole pixel em of the font ({FIRST} to {LAST}, 6 to 72 pt). Measured with Excel 16
 * through its COM object model (`Rows(n).AutoFit`, then `RowHeight`; issue #738), for the
 * regular face and the faces whose rows differ from it. Generated by
 * `src/core/scripts/xlsx/make-row-line-heights.py`.
 *
 * @module xlsx/layout/row-line-heights.generated
 */

/** The pixel em of each family's first row. */
export const ROW_PIXELS_FIRST_EM = {FIRST};

/** The pixel em of each family's last row. */
export const ROW_PIXELS_LAST_EM = {LAST};

/** The step in pixels that the letter `a` stands for is minus this. */
export const ROW_PIXELS_STEP_OFFSET = {STEP_OFFSET};

/**
 * One line per family: the lower-case font name, the row in pixels at the first pixel em, and one
 * letter per further pixel em for the step in pixels from the row before: `a` is -{STEP_OFFSET}, `b` is
 * -{STEP_OFFSET - 1} and so on, since hinting makes some rows shorter than the one before.
 */
export const ROW_PIXELS = `
{chr(10).join(entries)}
`;

/** The pixels that the letter `a` adds to a regular row is minus this. */
export const FACE_PIXELS_OFFSET = {FACE_OFFSET};

/**
 * The faces whose rows differ from the regular face's: one line per family and face (`b` bold,
 * `i` italic, `bi` bold italic), then one letter per pixel em from the first for the pixels the
 * face adds to the family's regular row (Calibri's table for Calibri): `a` adds -{FACE_OFFSET}, `{chr(97 + FACE_OFFSET)}` none,
 * `{chr(98 + FACE_OFFSET)}` one pixel. Pixel ems past the end of a line add none.
 */
export const FACE_PIXELS = `
{chr(10).join(faces)}
`;
"""
    with open(OUT, 'w', encoding='utf-8', newline='\n') as handle:
        handle.write(text)
    print(f'wrote {len(entries)} families and {len(faces)} faces to {OUT}')


main()
