# Reads the PDFs `docx-word-anchor-bottom-probe.ps1` exported from Word and records, in points
# from each page's top-left: every box's page and rectangle (box 1 red, box 2 blue) and the page
# and top of the words "anchor" and "after". Needs PyMuPDF.
#
#   python src/core/scripts/docx-word-anchor-bottom-pdf.py <pdf dir> <word-positions.json>
import json
import pathlib
import sys

import fitz  # PyMuPDF

source = pathlib.Path(sys.argv[1])
target = pathlib.Path(sys.argv[2])
build = (source / 'word-build.txt').read_text(encoding='utf-8-sig').strip()
r2 = lambda value: round(value, 2)
colours = {(1.0, 0.0, 0.0): 'box1', (0.0, 0.0, 1.0): 'box2'}
cases = {}
for pdf in sorted(source.glob('*.pdf')):
    document = fitz.open(pdf)
    case = {'pages': len(document)}
    for number, page in enumerate(document, start=1):
        for drawing in page.get_drawings():
            fill = drawing.get('fill')
            name = fill and colours.get(tuple(round(c, 2) for c in fill))
            if name:
                rect = drawing['rect']
                case[name] = {'page': number, 'top': r2(rect.y0), 'bottom': r2(rect.y1), 'left': r2(rect.x0)}
        for word in page.get_text('words'):
            if word[4] in ('anchor', 'after') and word[4] not in case:
                case[word[4]] = {'page': number, 'top': r2(word[1])}
    cases[pdf.stem] = case
target.write_text(
    json.dumps(
        {
            'wordBuild': build,
            'unit': 'pt',
            'page': {'width': 612, 'height': 792, 'marginTop': 72, 'marginBottom': 72},
            'cases': cases,
        },
        indent='\t',
    )
    + '\n',
    encoding='utf-8',
)
