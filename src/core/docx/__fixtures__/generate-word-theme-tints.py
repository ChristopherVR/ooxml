"""Records the colours Word 16 caches for theme tints and shades (word-theme-tints.json).

Builds documents whose paragraphs carry `w:themeColor` references with a stale `w:val`, opens
each one in Word through COM, saves it (Word rewrites every cached colour) and reads the values
back. The Office theme is recorded for every tint and shade byte; the other themes, with random
and edge-case colours, for a sample of bytes per colour, and paragraph shading, borders,
underlines and table cell shading for a sample of their own. Windows with Word 16 and pywin32 only: python generate-word-theme-tints.py
"""
import json
import os
import random
import re
import tempfile
import zipfile

import win32com.client

HERE = os.path.dirname(os.path.abspath(__file__))
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
SLOTS = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5',
         'accent6', 'hlink', 'folHlink']
TOKENS = ['dark1', 'light1', 'dark2', 'light2', 'accent1', 'accent2', 'accent3', 'accent4',
          'accent5', 'accent6', 'hyperlink', 'followedHyperlink']
THEME = open(os.path.join(HERE, 'word-theme-native.xml'), encoding='utf8').read()
OFFICE = ['000000', 'FFFFFF', '44546A', 'E7E6E6', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000',
          '5B9BD5', '70AD47', '0563C1', '954F72']
KINDS = {
    # kind: (element in the saved paragraph, attribute holding the cached colour, prefix)
    'color': ('color', 'val', 'theme'),
    'shd': ('shd', 'fill', 'themeFill'),
    'bdr': ('bottom', 'color', 'theme'),
    'u': ('u', 'color', 'theme'),
    'tc': ('shd', 'fill', 'themeFill'),
}


def paragraph(kind, token, attr, byte):
    ref = 'w:%s="%s" w:%s%s="%02X"' % ('themeFill' if kind in ('shd', 'tc') else 'themeColor', token,
                                       KINDS[kind][2], attr, byte)
    if kind == 'color':
        return '<w:p><w:r><w:rPr><w:color w:val="FF00FF" %s/></w:rPr><w:t>X</w:t></w:r></w:p>' % ref
    if kind == 'u':
        return ('<w:p><w:r><w:rPr><w:u w:val="single" w:color="FF00FF" %s/></w:rPr>'
                '<w:t>X</w:t></w:r></w:p>' % ref)
    if kind == 'tc':
        return ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr>'
                '<w:tcW w:w="2000" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="FF00FF" '
                '%s/></w:tcPr><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>' % ref)
    if kind == 'shd':
        return ('<w:p><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="FF00FF" %s/></w:pPr>'
                '<w:r><w:t>X</w:t></w:r></w:p>' % ref)
    return ('<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="24" w:space="1" w:color="FF00FF" '
            '%s/></w:pBdr></w:pPr><w:r><w:t>X</w:t></w:r></w:p>' % ref)


def build(path, colors, cases):
    theme = THEME
    for slot, value in zip(SLOTS, colors):
        theme = re.sub(r'<a:%s>.*?</a:%s>' % (slot, slot),
                       '<a:%s><a:srgbClr val="%s" /></a:%s>' % (slot, value, slot), theme)
    body = ''.join(paragraph(*case) for case in cases)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml',
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>')
        z.writestr('_rels/.rels',
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr('word/_rels/document.xml.rels',
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>')
        z.writestr('word/document.xml',
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="%s"><w:body>%s<w:sectPr/></w:body></w:document>' % (W, body))
        z.writestr('word/theme/theme1.xml', theme)


def measure(word, colors, cases, folder):
    source = os.path.join(folder, 'source.docx')
    saved = os.path.join(folder, 'saved.docx')
    build(source, colors, cases)
    doc = word.Documents.Open(source, False, False)
    try:
        doc.SaveAs2(saved, 16)
    finally:
        doc.Close(0)
    xml = zipfile.ZipFile(saved).read('word/document.xml').decode('utf8')
    pattern = r'<w:tcPr>.*?</w:tcPr>' if cases[0][0] == 'tc' else r'<w:p\b.*?</w:p>'
    paragraphs = re.findall(pattern, xml)
    assert len(paragraphs) == len(cases)
    values = []
    for (kind, _token, _attr, _byte), p in zip(cases, paragraphs):
        element, attribute, _ = KINDS[kind]
        match = re.search(r'<w:%s ([^>]*)/>' % element, p)
        values.append(dict(re.findall(r'w:(\w+)="([^"]*)"', match.group(1)))[attribute])
    return values


def main():
    rng = random.Random(20261206)
    themes = [OFFICE,
              ['0E2841', 'E8E8E8', '156082', 'E97132', '196B24', '0F9ED5', 'A02B93', '4EA72E',
               '467886', '96607D', '000000', 'FFFFFF'],
              ['FF0000', '00FF00', '0000FF', 'FFFF00', '00FFFF', 'FF00FF', '808080', '7F7F7F',
               '010101', 'FEFEFE', '800000', '008080']]
    themes += [['%06X' % rng.randrange(1 << 24) for _ in SLOTS] for _ in range(4)]
    word = win32com.client.DispatchEx('Word.Application')
    word.Visible = False
    word.DisplayAlerts = 0
    word.UserName = 'Test User'
    word.UserInitials = 'TU'
    result = {'source': 'Microsoft Word %s' % word.Version, 'themes': []}
    try:
        with tempfile.TemporaryDirectory() as folder:
            for index, colors in enumerate(themes):
                full = index == 0
                cases = []
                for token in TOKENS:
                    for attr in ('Tint', 'Shade'):
                        offset = rng.randrange(16)
                        bytes_ = range(256) if full else range(offset, 255, 16)
                        cases += [('color', token, attr, byte) for byte in bytes_]
                values = measure(word, colors, cases, folder)
                entry = {'colors': dict(zip(SLOTS, colors)), 'color': {}}
                for (_kind, token, attr, byte), value in zip(cases, values):
                    entry['color'].setdefault(token + attr, []).append('%02X%s' % (byte, value))
                for key in entry['color']:
                    entry['color'][key] = ' '.join(entry['color'][key])
                if index == 3:
                    for kind in ('shd', 'bdr', 'u'):
                        sample = [(kind, rng.choice(TOKENS), rng.choice(('Tint', 'Shade')),
                                   rng.randrange(256)) for _ in range(96)]
                        entry[kind] = [
                            '%s %s %02X %s' % (token, attr, byte, value)
                            for (_k, token, attr, byte), value in
                            zip(sample, measure(word, colors, sample, folder))]
                result['themes'].append(entry)
            # Table cell shading, over a theme of its own.
            cells = random.Random(7)
            colors = ['%06X' % cells.randrange(1 << 24) for _ in SLOTS]
            sample = [('tc', cells.choice(TOKENS), cells.choice(('Tint', 'Shade')),
                       cells.randrange(255)) for _ in range(128)]
            result['themes'].append({
                'colors': dict(zip(SLOTS, colors)), 'color': {},
                'tc': ['%s %s %02X %s' % (token, attr, byte, value)
                       for (_k, token, attr, byte), value in
                       zip(sample, measure(word, colors, sample, folder))]})
    finally:
        if word.Documents.Count == 0:
            word.Quit()
    with open(os.path.join(HERE, 'word-theme-tints.json'), 'w', encoding='utf8',
              newline='\n') as out:
        json.dump(result, out, indent='\t')
        out.write('\n')


main()
