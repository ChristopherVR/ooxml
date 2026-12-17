# Reads the PDFs probe.ps1 exported (pdf/<name>.pdf, listed in its JSON output saved as cases.json)
# with PyMuPDF and writes word-probe.json: the body lines on page 1 and the page and glyph-box
# bottom of every note line. Run: powershell -File probe.ps1 > cases.json; python -I analyze.py
import json, os, re

import fitz

root = os.path.dirname(os.path.abspath(__file__))
data = json.load(open(os.path.join(root, 'cases.json'), encoding='utf-8-sig'))
cases = []
for case in data['cases']:
    body = 0
    notes = []
    for number, page in enumerate(fitz.open(os.path.join(root, 'pdf', case['name'] + '.pdf')), 1):
        for _x0, _y0, _x1, y1, word, *_ in page.get_text('words'):
            if re.match(r'L\d', word) and number == 1:
                body += 1
            note = re.match(r'N(\d)', word)
            if note:
                notes.append({'line': int(note.group(1)), 'page': number, 'bottomPt': round(y1, 2)})
    keys = ('widowControl', 'noteLines', 'lead', 'afterPt')
    cases.append({**{key: case[key] for key in keys}, 'bodyLinesPage1': body, 'notes': notes})
lines = [json.dumps(case, separators=(',', ':')) for case in cases]
with open(os.path.join(root, 'word-probe.json'), 'w', newline='\n') as out:
    out.write('{\n "wordBuild": "%s",\n' % data['wordBuild'])
    out.write(' "unit": "points from the page top; bottomPt is the bottom of the note line\'s glyph box",\n')
    out.write(' "cases": [\n' + ',\n'.join('  ' + line for line in lines) + '\n ]\n}\n')
