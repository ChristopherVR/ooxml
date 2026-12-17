"""Generate src/core/text/font-metrics/office-symbol-coverage.generated.ts.

Reads only the `cmap` coverage of the symbol blocks (U+2190-U+2BFF: Arrows, Mathematical
Operators, Miscellaneous Technical, Control Pictures, OCR, Enclosed Alphanumerics, Box Drawing,
Block Elements, Geometric Shapes, Miscellaneous Symbols, Dingbats, Miscellaneous Mathematical
Symbols-A, Supplemental Arrows-A, Braille Patterns, Supplemental Arrows-B, Miscellaneous
Mathematical Symbols-B, Supplemental Mathematical Operators, Miscellaneous Symbols and Arrows) of
the regular face of every font family in the Windows font folder with fontTools, for the families
`office-font-metrics.generated.ts` lists (the same source as `make-office-font-leading.py`). No
glyph, outline or other font data is read or written: only which code points each face maps.

Coverage differs between Windows builds (Segoe UI Symbol, Segoe UI Emoji, Yu Gothic and Roboto
change), so the table header records the build it was read on.

    python -I src/core/scripts/docx/make-office-symbol-coverage.py

The table is then formatted with the repository's oxfmt (`bunx oxfmt`), as committed.
"""

import os
import platform
import re
import shutil
import subprocess
import sys

from fontTools.ttLib import TTCollection, TTFont

ROOT = os.path.join(os.path.dirname(__file__), '..', '..')
TABLE = os.path.join(ROOT, 'text', 'font-metrics', 'office-font-metrics.generated.ts')
OUT = os.path.join(ROOT, 'text', 'font-metrics', 'office-symbol-coverage.generated.ts')
FONTS = os.path.join(os.environ.get('WINDIR', r'C:\Windows'), 'Fonts')
START, END = 0x2190, 0x2BFF
DIGITS = '0123456789abcdefghijklmnopqrstuvwxyz'

wanted = set(re.findall(r"\['([^']+)', \[", open(TABLE, encoding='utf-8').read()))


def base36(value):
    text = ''
    while True:
        value, digit = divmod(value, 36)
        text = DIGITS[digit] + text
        if not value:
            return text


def faces(path):
    if path.lower().endswith('.ttc'):
        return list(TTCollection(path, lazy=True).fonts)
    return [TTFont(path, lazy=True, fontNumber=0)]


def packed(codes):
    """`codes` as comma-separated `gap[.span]` pairs, gaps counted from the previous range."""
    pairs, nxt, run = [], START, None
    for code in sorted(codes) + [None]:
        if run and code == run[1] + 1:
            run[1] = code
            continue
        if run:
            gap, span = run[0] - nxt, run[1] - run[0]
            pairs.append(base36(gap) + ('.' + base36(span) if span else ''))
            nxt = run[1] + 1
        run = [code, code] if code is not None else None
    return ','.join(pairs)


found = {}
for name in sorted(os.listdir(FONTS)):
    if not name.lower().endswith(('.ttf', '.otf', '.ttc')):
        continue
    try:
        for font in faces(os.path.join(FONTS, name)):
            family = (font['name'].getDebugName(1) or '').strip().lower()
            subfamily = (font['name'].getDebugName(2) or '').strip().lower()
            if (
                family not in wanted
                or family in found
                or subfamily not in ('regular', 'normal', 'roman', 'book')
            ):
                continue
            cmap = font.getBestCmap() or {}
            codes = [code for code in cmap if START <= code <= END]
            if codes:
                found[family] = packed(codes)
    except Exception as error:  # an unreadable file is skipped
        print(f'skipped {name}: {error}', file=sys.stderr)

build = platform.version()
rows = '\n'.join(f"\t['{k}', '{v}']," for k, v in sorted(found.items()))
open(OUT, 'w', encoding='utf-8', newline='\n').write(f"""/**
 * Which characters of the symbol blocks (U+2190-U+2BFF: arrows, mathematical operators,
 * technical symbols, enclosed alphanumerics, box drawing, geometric shapes, miscellaneous
 * symbols, dingbats) the regular face of each Windows and Office font maps, read from the
 * fonts' `cmap` tables on Windows {build}. GENERATED FILE: do not hand-edit; regenerate with
 * `python -I src/core/scripts/docx/make-office-symbol-coverage.py` (coverage differs between
 * Windows builds, so note the build when it changes).
 *
 * Each entry lists ranges as comma-separated base-36 `gap[.span]` pairs: `gap` code points after
 * the end of the previous range (or after U+218F) the range starts, and it spans `span` more.
 */
export const SYMBOL_BLOCK_START = 0x{START:x};
export const SYMBOL_BLOCK_END = 0x{END:x};

export const OFFICE_SYMBOL_COVERAGE: ReadonlyMap<string, string> = new Map([
{rows}
]);
""")
bunx = shutil.which('bunx')
if bunx:
    subprocess.run([bunx, 'oxfmt', os.path.abspath(OUT)], check=True, cwd=os.path.join(ROOT, '..', '..'))
else:
    print('bunx not found: format the table with `bunx oxfmt` before committing', file=sys.stderr)
print(len(found), 'of', len(wanted), 'on Windows', build)
