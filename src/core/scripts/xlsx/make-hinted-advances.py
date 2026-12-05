"""Generate src/core/xlsx/layout/hinted-advances.generated.ts.

Excel measures wrapped text with the whole-pixel advances of the font at its pixel em: on screen
for row AutoFit, and at the 600 dpi printer's em in its PDF export (issue #752). Those are the
design advances rounded to whole pixels, except for the characters hinting makes narrower or
wider at each em. The input is the output of `gdi-glyph-advances.ps1` (GDI's own text extents
and ascents); the table keeps, per family and face:

- `units`: the design advances of printable ASCII in 1/2048 em, measured at a 2048 px em;
- `screen` and `print`: per pixel em (8 to 48, then the printer ems of `PRINT_EMS`), the
  characters whose whole-pixel advance differs from `Math.round(units * em / 2048)`, encoded as
  a length character (`'0'` plus the count) and the characters one pixel narrower, then a length
  character and the characters one pixel wider (a character appears once per pixel);
- `slant` (italic faces): Excel's allowance for italic text, `floor(ascent / 5)` px with the
  font's GDI ascent, per screen em then printer em, as `'0'` plus the pixels.

Accented Latin letters whose design advance equals their base letter's in every face are measured
as that letter (`ACCENTED` and `ACCENT_BASES`).

    python -I src/core/scripts/xlsx/make-hinted-advances.py advances.tsv

The output is formatted with the repository's oxfmt, so it is stable under `bun run fmt`.
"""

import math
import os
import re
import subprocess
import sys
import unicodedata

HERE = os.path.dirname(__file__)
OUT = os.path.join(HERE, '..', '..', 'xlsx', 'layout', 'hinted-advances.generated.ts')
ASCII = list(range(32, 127))
FACES = ('regular', 'bold', 'italic', 'bolditalic')
SCREEN_EMS = list(range(8, 49))
UNITS = 2048
# GDI emboldens Calibri Light (no bold face is installed), which Excel does not follow.
SYNTHETIC = {('calibri light', 'bold'), ('calibri light', 'bolditalic')}


def rounded(units, em):
    """`Math.round(units * em / 2048)`, as the runtime computes it."""
    return math.floor(units * em / UNITS + 0.5)


def load(path):
    rows = {}
    codes = None
    for line in open(path, encoding='utf-8-sig'):
        cells = line.rstrip('\r\n').split('\t')
        if cells[0] == 'family':
            codes = [int(v) for v in cells[5].split()[2:]]
            continue
        family, face, ppem = cells[0].lower(), cells[1], int(cells[2])
        if cells[3].lower() != family:
            raise SystemExit(f'{family} {face}: GDI picked {cells[3]}')
        widths = dict(zip(codes, (int(v) for v in cells[5].split())))
        rows.setdefault(family, {}).setdefault(face, {})[ppem] = (int(cells[4]), widths)
    return rows, codes


def changes(widths, units, em):
    narrower, wider = '', ''
    for code in ASCII:
        delta = widths[code] - rounded(units[code], em)
        if delta < 0:
            narrower += chr(code) * -delta
        else:
            wider += chr(code) * delta
    return length(narrower) + narrower + length(wider) + wider


def length(part):
    """`'0'` plus the length of `part`, past 77 as `'~'` and `'0'` plus the rest."""
    count = len(part)
    if count >= 2 * 78:
        raise SystemExit(f'{count} changes at one em')
    return chr(48 + count) if count < 78 else '~' + chr(48 + count - 78)


def main():
    rows, codes = load(sys.argv[1])
    print_ems = sorted({math.floor(h / 2 * 600 / 72 + 0.5) for h in range(12, 73)})
    included = [(f, face) for f in rows for face in FACES if (f, face) not in SYNTHETIC]
    accented, bases = '', ''
    for code in codes:
        if code < 160:
            continue
        # The no-break space is laid out as a space; other letters by their canonical base.
        decomposed = ' ' if code == 160 else unicodedata.normalize('NFD', chr(code))
        base = ord(decomposed[0])
        if not 32 <= base <= 126 or (len(decomposed) == 1 and code != 160):
            continue
        if all(rows[f][face][UNITS][1][code] == rows[f][face][UNITS][1][base] for f, face in included):
            accented += chr(code)
            bases += chr(base)
    blocks = []
    for family in rows:
        faces = []
        for face in FACES:
            if (family, face) in SYNTHETIC:
                continue
            measured = rows[family][face]
            units = measured[UNITS][1]
            fields = [
                ('units', ' '.join(str(units[code]) for code in ASCII)),
                ('screen', ''.join(changes(measured[em][1], units, em) for em in SCREEN_EMS)),
                ('print', ''.join(changes(measured[em][1], units, em) for em in print_ems)),
            ]
            if 'italic' in face:
                slants = [measured[em][0] // 5 for em in SCREEN_EMS + print_ems]
                fields.append(('slant', ''.join(chr(48 + slant) for slant in slants)))
            body = ''.join(f'\t\t\t{key}: {ts_string(value)},\n' for key, value in fields)
            faces.append(f'\t\t{face}: {{\n{body}\t\t}},\n')
        blocks.append(f'\t{ts_key(family)}: {{\n{"".join(faces)}\t}},\n')
    text = f"""/**
 * The whole-pixel advances Excel measures wrapped text with (issue #752): on screen at the pixel
 * em for row AutoFit, and at the 600 dpi printer's pixel em in its PDF export. Per family and face:
 * `units`, the design advances of printable ASCII in 1/2048 em; `screen` and `print`, per pixel
 * em (`SCREEN_EMS`, then `PRINT_EMS`), the characters whose advance differs from
 * `Math.round(units * em / 2048)`, as `'0'` plus their count then those one pixel narrower, and
 * the same for those one pixel wider (a character appears once per pixel, and a count past 77 is
 * `'~'` then `'0'` plus the rest); `slant` (italic
 * faces), the pixels Excel adds to italic text, `floor(ascent / 5)`, per screen then printer em,
 * as `'0'` plus the pixels. Measured as GDI's text extents (`GetTextExtentPoint32`) and ascents.
 * Loaded on demand (see `hinted-advances.ts`). Generated by
 * `src/core/scripts/xlsx/make-hinted-advances.py`: do not edit by hand.
 *
 * @module xlsx/layout/hinted-advances.generated
 */

/** The first and last screen pixel em measured. */
export const SCREEN_EMS: readonly [number, number] = [{SCREEN_EMS[0]}, {SCREEN_EMS[-1]}];

/** The printer pixel ems measured: every half point from 6 to 36 pt at 600 dpi. */
export const PRINT_EMS: readonly number[] = [{', '.join(str(em) for em in print_ems)}];

/** Accented letters measured as the letter of `ACCENT_BASES` at the same index. */
export const ACCENTED = {ts_string(accented)};

export const ACCENT_BASES = {ts_string(bases)};

export const HINTED_ADVANCES: Readonly<
	Record<string, Readonly<Record<string, Readonly<Record<string, string>>>>>
> = {{
{''.join(blocks)}}};
"""
    with open(OUT, 'w', encoding='utf-8', newline='\n') as out:
        out.write(text)
    # The repository's formatter lays the long strings out; the file is then stable under it.
    root = os.path.join(HERE, '..', '..', '..', '..')
    target = os.path.relpath(OUT, root).replace(os.sep, '/')
    subprocess.run(f'npx --no-install oxfmt {target}', cwd=root, check=True, shell=True)


def ts_string(value):
    return "'" + value.replace('\\', '\\\\').replace("'", "\\'") + "'"


def ts_key(family):
    return family if re.fullmatch(r'[a-z]+', family) else ts_string(family)


if __name__ == '__main__':
    main()
