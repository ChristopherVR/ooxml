# Records how Word lays out the hand-written tables of a case file: the grid it saves, and for the
# cases marked `draw` the lines, fills and text positions of its PDF export (in points from the
# page's top-left). The case file holds each document's body, so the tests build the same
# documents; this script only fills in `grid`, `pages` and `wordBuild`.
#
#   python src/core/scripts/docx-word-table-cases.py <case file.json> [<case name pattern>]
#
# It starts its own hidden Word through the documented COM object model and goes on only when the
# application is a process that was not there before: Word can hand over one that is running, which
# is then left alone. The documents are opened read-only from a temporary folder and closed without
# saving, macros and alerts are off for this process only, and nothing is set on
# `Application.Options` or any other object that Word stores for the user. Needs pywin32 and PyMuPDF.
import ctypes
import json
import pathlib
import re
import subprocess
import sys
import tempfile
import zipfile
from ctypes import wintypes

import fitz  # PyMuPDF
import win32com.client

NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
XML = '<?xml version="1.0" encoding="UTF-8"?>'
OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PACKAGE = 'http://schemas.openxmlformats.org/package/2006'
MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
SECTION = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'


def write_docx(path, body, mode, styles):
    overrides = ''.join(
        f'<Override PartName="/word/{name}.xml" ContentType="{MAIN}.{kind}+xml"/>'
        for name, kind in (('document', 'document.main'), ('styles', 'styles'), ('settings', 'settings'))
    )
    files = {
        '[Content_Types].xml': f'{XML}<Types xmlns="{PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{overrides}</Types>',
        '_rels/.rels': f'{XML}<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="rId1" Type="{OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>',
        'word/_rels/document.xml.rels': f'{XML}<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="rId1" Type="{OFFICE}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="{OFFICE}/settings" Target="settings.xml"/></Relationships>',
        'word/styles.xml': f'{XML}<w:styles {NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>{styles}</w:styles>',
        'word/settings.xml': f'{XML}<w:settings {NS}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>',
        'word/document.xml': f'{XML}<w:document {NS}><w:body>{body}{SECTION}</w:body></w:document>',
    }
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as package:
        for name, text in files.items():
            package.writestr(name, text)


def word_processes():
    listed = subprocess.run(
        ['tasklist', '/FI', 'IMAGENAME eq WINWORD.EXE', '/FO', 'CSV', '/NH'], capture_output=True, text=True
    ).stdout
    return {int(pid) for pid in re.findall(r'"WINWORD\.EXE","(\d+)"', listed)}


def own_word():
    before = word_processes()
    word = win32com.client.DispatchEx('Word.Application')
    started = word_processes() - before
    if len(started) != 1 or word.Documents.Count or word.Visible:
        raise SystemExit(f'Not certain of a Word of its own (new processes {started}): left alone.')
    # The window of a document says which process answers.
    document = word.Documents.Add(Visible=False)
    process = wintypes.DWORD()
    ctypes.windll.user32.GetWindowThreadProcessId(
        wintypes.HWND(document.ActiveWindow.Hwnd), ctypes.byref(process)
    )
    document.Close(0)
    if process.value not in started:
        raise SystemExit(f'Word answers from process {process.value}, not {started}: left alone.')
    word.DisplayAlerts = 0
    word.AutomationSecurity = 3
    return word


def saved_grids(path):
    with zipfile.ZipFile(path) as package:
        xml = package.read('word/document.xml').decode('utf8')
    grids = re.findall(r'<w:tblGrid>.*?</w:tblGrid>', xml)
    return [[int(width) for width in re.findall(r'<w:gridCol w:w="(\d+)"', grid)] for grid in grids]


def drawn_pages(path, line_colours):
    """Per page: thin boxes in a border colour as lines, every other fill, and the texts."""
    hexed = lambda colour: ''.join('%02X' % round(part * 255) for part in colour)
    tenth = lambda value: round(value, 1)
    pages = []
    with fitz.open(path) as pdf:
        for page in pdf:
            lines, fills = {}, {}
            for drawing in page.get_drawings():
                if not drawing.get('fill'):
                    continue
                colour, rect = hexed(drawing['fill']), drawing['rect']
                if colour not in line_colours:
                    old = fills.get(colour, rect)
                    fills[colour] = old | rect
                    continue
                if abs(rect.width - rect.height) < 0.06:
                    continue  # the corner of two lines
                upright = rect.width < rect.height
                key = (colour, 'V' if upright else 'H', tenth(rect.x0 if upright else rect.y0))
                lines.setdefault(key, []).append(
                    (rect.y0, rect.y1) if upright else (rect.x0, rect.x1)
                )
            joined = []
            for key, parts in sorted(lines.items()):
                runs = []
                for start, end in sorted(parts):
                    if runs and start <= runs[-1][1] + 0.6:
                        runs[-1][1] = max(runs[-1][1], end)
                    else:
                        runs.append([start, end])
                joined += [[*key, tenth(start), tenth(end)] for start, end in runs]
            texts = [
                [span['text'].strip(), tenth(span['origin'][0]), tenth(span['origin'][1])]
                for block in page.get_text('dict')['blocks']
                for line in block.get('lines', [])
                for span in line['spans']
                if span['text'].strip()
            ]
            pages.append({
                'lines': joined,
                'fills': [[c, *map(tenth, (r.x0, r.y0, r.x1, r.y1))] for c, r in sorted(fills.items())],
                'texts': texts,
            })
    return pages


def as_json(recorded):
    """One line per case: the file is data, and a changed case is one changed line."""
    cases = ',\n'.join(
        f'\t\t{json.dumps(name)}: {json.dumps(case, ensure_ascii=False)}'
        for name, case in recorded['cases'].items()
    )
    head = ''.join(
        f'\t{json.dumps(key)}: {json.dumps(value, ensure_ascii=False)},\n'
        for key, value in recorded.items()
        if key != 'cases'
    )
    return f'{{\n{head}\t"cases": {{\n{cases}\n\t}}\n}}\n'


def main():
    target = pathlib.Path(sys.argv[1])
    wanted = re.compile(sys.argv[2] if len(sys.argv) > 2 else '')
    recorded = json.loads(target.read_text(encoding='utf8'))
    parts = recorded.get('parts', {})
    fill_in = lambda text: re.sub(r'\{(\w+)\}', lambda part: parts[part[1]], text)
    word = own_word()
    try:
        recorded['wordBuild'] = word.Build
        line_colours = recorded.get('lineColours', [])
        with tempfile.TemporaryDirectory() as folder:
            for name, case in recorded['cases'].items():
                if not wanted.search(name):
                    continue
                source = pathlib.Path(folder) / f'{name}.docx'
                saved = source.with_suffix('.saved.docx')
                write_docx(source, fill_in(case['body']), case.get('mode', 15), fill_in(case.get('styles', '')))
                document = word.Documents.Open(str(source), False, True, False, Visible=False)
                try:
                    if case.get('draw'):
                        document.ExportAsFixedFormat(str(source.with_suffix('.pdf')), 17)
                    document.SaveAs2(str(saved), 12, AddToRecentFiles=False)
                finally:
                    document.Close(0)
                grids = saved_grids(saved)
                if grids:
                    case['grid'] = grids[0]
                if len(grids) > 1 and not case.get('draw'):
                    case['nestedGrid'] = grids[1]
                if case.get('draw'):
                    case['pages'] = drawn_pages(source.with_suffix('.pdf'), line_colours)
                print(name, case.get('grid'))
    finally:
        word.Quit(0)
    target.write_text(as_json(recorded), encoding='utf8', newline='\n')


if __name__ == '__main__':
    main()
