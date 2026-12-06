"""Records the theme reference Word 16 saves for each step of its Theme Colors grid
(word-theme-picker-variants.json).

Colours a paragraph per column (Background 1, Text 1, Background 2, Text 2, Accent 1-6) and per
+/-N% step through the object model (Font.TextColor.ObjectThemeColor and TintAndShade), saves
the document and reads back w:themeColor, w:themeTint/w:themeShade and the cached w:val. The
object model truncates TintAndShade to a byte; the grid itself rounds (theme-picker.ts), so these
rows check the token of each column and the colour cached for each byte.
Windows with Word 16 and pywin32 only: python generate-word-theme-picker-variants.py
"""
import json
import os
import re
import tempfile
import zipfile

import win32com.client

HERE = os.path.dirname(os.path.abspath(__file__))
# WdThemeColorIndex: wdThemeColorBackground1 = 12 ... wdThemeColorText2 = 15, Accent1-6 = 4-9.
COLUMNS = [(12, 'Background 1'), (13, 'Text 1'), (14, 'Background 2'), (15, 'Text 2')] + [
    (4 + i, 'Accent %d' % (i + 1)) for i in range(6)]
PERCENTS = [5, 10, 15, 25, 35, 40, 50, 60, 75, 80, 90]


def main():
    cases = []
    for index, name in COLUMNS:
        cases.append((index, name, 0))
        for percent in PERCENTS:
            cases += [(index, name, percent), (index, name, -percent)]
    word = win32com.client.DispatchEx('Word.Application')
    word.Visible = False
    word.DisplayAlerts = 0
    word.UserName = 'Test User'
    word.UserInitials = 'TU'
    result = {'source': 'Microsoft Word %s' % word.Version, 'rows': []}
    with tempfile.TemporaryDirectory() as folder:
        saved = os.path.join(folder, 'saved.docx')
        try:
            doc = word.Documents.Add()
            try:
                doc.Content.Text = '\r'.join('X' for _ in cases)
                for i, (index, _name, percent) in enumerate(cases):
                    color = doc.Paragraphs(i + 1).Range.Font.TextColor
                    color.ObjectThemeColor = index
                    color.TintAndShade = percent / 100
                doc.SaveAs2(saved, 16)
            finally:
                doc.Close(0)
        finally:
            if word.Documents.Count == 0:
                word.Quit()
        xml = zipfile.ZipFile(saved).read('word/document.xml').decode('utf8')
    for (_index, name, percent), p in zip(cases, re.findall(r'<w:p\b.*?</w:p>', xml)):
        attrs = dict(re.findall(r'w:(\w+)="([^"]*)"', re.search(r'<w:color ([^>]*)/>', p).group(1)))
        step = ' '.join('%s=%s' % (key, attrs[key]) for key in ('themeTint', 'themeShade') if key in attrs)
        # column | TintAndShade in % | theme colour | tint or shade byte | cached colour
        result['rows'].append('%s|%d|%s|%s|%s' % (name, percent, attrs['themeColor'], step, attrs['val']))
    path = os.path.join(HERE, 'word-theme-picker-variants.json')
    with open(path, 'w', encoding='utf8', newline='\n') as out:
        json.dump(result, out, indent='\t')
        out.write('\n')


main()
