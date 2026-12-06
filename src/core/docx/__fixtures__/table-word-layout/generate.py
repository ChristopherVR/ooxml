# Generates the table layout fixtures (minimal WordprocessingML packages) measured against Word 16.
# `python generate.py [prefix...]` writes them to ./fixtures; `word-pdf.ps1` exports each with Word.
# w28 and w29 are w14 and w15 moved to A4 with 1800/1000-twip side margins.
import sys, zipfile
from pathlib import Path

OUT = Path(__file__).parent / 'fixtures'
OUT.mkdir(exist_ok=True)
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

CT = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>'''
RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'''
DOC_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>'''


def settings(extra='', mode=15):
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings {W}><w:defaultTabStop w:val="720"/><w:compat>{extra}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>'''


def styles(table_styles='', normal_ppr='', normal_rpr='', defaults_ppr='<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>', defaults_rpr=''):
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/>{defaults_rpr}</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>{defaults_ppr}</w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/><w:pPr>{normal_ppr}</w:pPr><w:rPr>{normal_rpr}</w:rPr></w:style>
<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:semiHidden/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
{table_styles}</w:styles>'''


def p(text, ppr='', rpr=''):
    run = f'<w:r>{f"<w:rPr>{rpr}</w:rPr>" if rpr else ""}<w:t xml:space="preserve">{text}</w:t></w:r>' if text else ''
    return f'<w:p>{f"<w:pPr>{ppr}</w:pPr>" if ppr else ""}{run}</w:p>'


ALL_BORDERS = '<w:tblBorders>' + ''.join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>' for s in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']) + '</w:tblBorders>'


def cell(content, width=3120, tcpr=''):
    if isinstance(content, str) and not content.startswith('<'):
        content = p(content)
    elif isinstance(content, list):
        content = ''.join(p(c) if isinstance(c, str) else c[0] for c in content)
    return f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{tcpr}</w:tcPr>{content or p("")}</w:tc>'


def row(cells, trpr=''):
    return f'<w:tr>{f"<w:trPr>{trpr}</w:trPr>" if trpr else ""}{"".join(cells)}</w:tr>'


def table(rows, grid=(3120, 3120, 3120), tblpr=None, style=None, look=None, borders=True, post=''):
    if tblpr is None:
        tblpr = ''
    s = f'<w:tblStyle w:val="{style}"/>' if style else ''
    lk = look or ''
    b = ALL_BORDERS if borders else ''
    return f'<w:tbl><w:tblPr>{s}{tblpr}<w:tblW w:w="0" w:type="auto"/>{b}<w:tblLayout w:type="fixed"/>{post}{lk}</w:tblPr><w:tblGrid>{"".join(f"<w:gridCol w:w=\"{g}\"/>" for g in grid)}</w:tblGrid>{"".join(rows)}</w:tbl>'


def document(body, sect=''):
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document {W}><w:body>{body}<w:sectPr>{sect}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/></w:sectPr></w:body></w:document>'''


def write(name, body, sty=None, sett=None):
    if len(sys.argv) > 1 and not any(name.startswith(a) for a in sys.argv[1:]):
        return
    path = OUT / f'{name}.docx'
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        none = sett == 'NONE'
        z.writestr('[Content_Types].xml', CT.replace('<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>', '') if none else CT)
        z.writestr('_rels/.rels', RELS)
        z.writestr('word/_rels/document.xml.rels', DOC_RELS.replace('<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>', '') if none else DOC_RELS)
        z.writestr('word/document.xml', document(body))
        z.writestr('word/styles.xml', sty or styles())
        if sett != 'NONE':
            z.writestr('word/settings.xml', sett or settings())


def short_rows(n, prefix='r', start=1, trpr=''):
    return [row([cell(f'{prefix}{i} a'), cell(f'{prefix}{i} b'), cell(f'{prefix}{i} c')], trpr) for i in range(start, start + n)]


def long_cell(n, label='L'):
    return cell([f'{label} line {k}' for k in range(1, n + 1)])


HEADER = row([cell('Head A'), cell('Head B'), cell('Head C')], '<w:tblHeader/>')

# ---- pagination ----
write('p01-split-row', table([HEADER] + short_rows(30) + [row([long_cell(40), cell('side b'), cell('side c')])] + short_rows(5, 's')))
write('p02-cantsplit', table([HEADER] + short_rows(30) + [row([long_cell(25), cell('side b'), cell('side c')], '<w:cantSplit/>')] + short_rows(5, 's')))
write('p03-cantsplit-taller-than-page', table([HEADER] + short_rows(10) + [row([long_cell(70), cell('side b'), cell('side c')], '<w:cantSplit/>')] + short_rows(5, 's')))
write('p25-cantsplit-fits-without-header', table([HEADER] + short_rows(10) + [row([long_cell(46), cell('side b'), cell('side c')], '<w:cantSplit/>')] + short_rows(5, 's')))
write('p26-row-taller-than-page-no-cantsplit', table([HEADER] + short_rows(10) + [row([long_cell(70), cell('side b'), cell('side c')])] + short_rows(5, 's')))
write('p04-exact-height-at-break', table(short_rows(40) + [row([long_cell(3), cell('x'), cell('y')], '<w:trHeight w:val="4320" w:hRule="exact"/>')] + short_rows(5, 's')))
write('p05-exact-taller-than-page', table(short_rows(10) + [row([long_cell(60), cell('x'), cell('y')], '<w:trHeight w:val="14400" w:hRule="exact"/>')] + short_rows(5, 's')))
write('p06-atleast-height-at-break', table(short_rows(40) + [row([long_cell(3), cell('x'), cell('y')], '<w:trHeight w:val="4320" w:hRule="atLeast"/>')] + short_rows(5, 's')))
vm = []
for i in range(1, 11):
    first = cell([f'M line {k}' for k in range(1, 6)], tcpr='<w:vMerge w:val="restart"/>') if i == 1 else cell('', tcpr='<w:vMerge/>')
    vm.append(row([first, cell(f'v{i} b'), cell(f'v{i} c')]))
write('p07-vmerge-across-break', table(short_rows(42) + vm + short_rows(3, 's')))
vm2 = []
for i in range(1, 6):
    first = cell([f'M line {k}' for k in range(1, 21)], tcpr='<w:vMerge w:val="restart"/>') if i == 1 else cell('', tcpr='<w:vMerge/>')
    vm2.append(row([first, cell(f'v{i} b'), cell(f'v{i} c')]))
write('p08-vmerge-long-content', table(short_rows(40) + vm2 + short_rows(3, 's')))
nested = table([row([cell(f'n{i} a', 2000), cell(f'n{i} b', 2000)]) for i in range(1, 31)], grid=(2000, 2000))
two = lambda n, pre='r': [row([cell(f'{pre}{i} a', 6240), cell(f'{pre}{i} c')]) for i in range(1, n + 1)]
write('p19-nested-split', table(two(30) + [row([cell(p('before nested') + nested + p('after nested'), 6240), cell('side c')])] + two(3, 's'), grid=(6240, 3120)))
kn = '<w:keepNext/>'
keep_rows = [row([cell([(p(f'k{i} a', kn),)]), cell([(p(f'k{i} b', kn),)]), cell([(p(f'k{i} c', kn),)])]) for i in range(1, 11)]
write('p10-keepnext-rows', table(short_rows(40) + keep_rows + short_rows(3, 's')))
write('p11-two-header-rows', table([HEADER, row([cell('Sub A'), cell('Sub B'), cell('Sub C')], '<w:tblHeader/>')] + short_rows(70)))
float_pr = '<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="1"/>'
w2000 = lambda n: [row([cell(f'r{i} {c}', 2000) for c in 'abc']) for i in range(1, n + 1)]
write('p21-floating-split', p('Intro paragraph') * 1 + table(w2000(70), tblpr=float_pr, grid=(2000, 2000, 2000)) + p('After the floating table'))
write('p22-floating-donotbreak', p('Intro paragraph') + table(w2000(70), tblpr=float_pr, grid=(2000, 2000, 2000)) + p('After the floating table'), sett=settings('<w:doNotBreakWrappedTables/>'))
write('p23-floating-short-donotbreak', p('Intro paragraph') + table(w2000(40), tblpr=float_pr.replace('w:tblpY="1"', 'w:tblpY="6000"'), grid=(2000, 2000, 2000)) + p('After the floating table'), sett=settings('<w:doNotBreakWrappedTables/>'))
write('p24-floating-short-breaks', p('Intro paragraph') + table(w2000(40), tblpr=float_pr.replace('w:tblpY="1"', 'w:tblpY="6000"'), grid=(2000, 2000, 2000)) + p('After the floating table'))
write('p27-floating-short-donotbreak-mode14', p('Intro paragraph') + table(w2000(40), tblpr=float_pr.replace('w:tblpY="1"', 'w:tblpY="6000"'), grid=(2000, 2000, 2000)) + p('After the floating table'), sett=settings('<w:doNotBreakWrappedTables/>', 14))
write('p28-floating-donotbreak-mode14', p('Intro paragraph') + table(w2000(70), tblpr=float_pr, grid=(2000, 2000, 2000)) + p('After the floating table'), sett=settings('<w:doNotBreakWrappedTables/>', 14))
write('p29-floating-short-mode14', p('Intro paragraph') + table(w2000(40), tblpr=float_pr.replace('w:tblpY="1"', 'w:tblpY="6000"'), grid=(2000, 2000, 2000)) + p('After the floating table'), sett=settings('', 14))
write('p14-wide-fixed', table([row([cell(f'w{i} {c}', 5000) for c in 'abc']) for i in range(1, 4)], grid=(5000, 5000, 5000)))
cm = '<w:tblCellMar><w:top w:w="288" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="288" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>'
write('p15-cell-margins-split', table(short_rows(25) + [row([long_cell(40), cell('side b'), cell('side c')])] + short_rows(3, 's'), post=cm))
thick = '<w:tblBorders>' + ''.join(f'<w:{s} w:val="single" w:sz="24" w:space="0" w:color="FF0000"/>' for s in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']) + '</w:tblBorders>'
write('p16-thick-borders-split', table(short_rows(30) + [row([long_cell(40), cell('side b'), cell('side c')])] + short_rows(3, 's')).replace(ALL_BORDERS, thick))
write('p17-header-cantsplit-body', table([HEADER] + [row([long_cell(12), cell('b'), cell('c')], '<w:cantSplit/>') for _ in range(8)]))
autofit_wide = table([row([cell(f'wide{i} ' + 'x' * 60, 5000) for _ in range(3)]) for i in range(1, 3)], grid=(5000, 5000, 5000)).replace('<w:tblLayout w:type="fixed"/>', '')
write('p18-wide-autofit', autofit_wide)
# ---- style precedence ----
def shd(fill):
    return f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>'


def region(kind, tcpr='', ppr='', rpr='', tblpr=''):
    return f'<w:tblStylePr w:type="{kind}">{f"<w:pPr>{ppr}</w:pPr>" if ppr else ""}{f"<w:rPr>{rpr}</w:rPr>" if rpr else ""}<w:tblPr>{tblpr}</w:tblPr><w:tcPr>{tcpr}</w:tcPr></w:tblStylePr>'


def tstyle(sid, inner, tblpr='', ppr='', rpr='', tcpr='', extra_tblpr=''):
    return f'<w:style w:type="table" w:styleId="{sid}"><w:name w:val="{sid}"/><w:basedOn w:val="TableNormal"/>{f"<w:pPr>{ppr}</w:pPr>" if ppr else ""}{f"<w:rPr>{rpr}</w:rPr>" if rpr else ""}<w:tblPr>{extra_tblpr}{tblpr}</w:tblPr>{f"<w:tcPr>{tcpr}</w:tcPr>" if tcpr else ""}{inner}</w:style>'


LOOK_ALL = '<w:tblLook w:val="04E0" w:firstRow="1" w:lastRow="1" w:firstColumn="1" w:lastColumn="1" w:noHBand="1" w:noVBand="1"/>'
LOOK_BANDS = '<w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="0"/>'


def grid_rows(n, m, w=1800, label='c'):
    return [row([cell(f'{label}{i}{j}', w) for j in range(m)]) for i in range(n)]


edges = region('firstRow', shd('FF0000')) + region('lastRow', shd('00FF00')) + region('firstCol', shd('0000FF')) + region('lastCol', shd('FFFF00'))
write('s01-edge-order', table(grid_rows(4, 4), grid=(1800,) * 4, style='TS', look=LOOK_ALL, borders=False), styles(tstyle('TS', edges)))
corners = edges + region('nwCell', shd('808080')) + region('seCell', shd('00FFFF')) + region('neCell', shd('FF00FF')) + region('swCell', shd('800000'))
write('s02-corner-cells', table(grid_rows(4, 4), grid=(1800,) * 4, style='TS', look=LOOK_ALL, borders=False), styles(tstyle('TS', corners)))
bands = region('band1Horz', shd('FF0000')) + region('band2Horz', shd('00FF00'))
write('s03-row-band-size-2', table(grid_rows(7, 3), grid=(1800,) * 3, style='TS', look=LOOK_BANDS.replace('w:noVBand="0"', 'w:noVBand="1"'), borders=False), styles(tstyle('TS', bands, '<w:tblStyleRowBandSize w:val="2"/>')))
vbands = region('band1Vert', shd('0000FF')) + region('band2Vert', shd('FFFF00'))
write('s04-col-band-size-2', table(grid_rows(2, 7, 1200), grid=(1200,) * 7, style='TS', look=LOOK_BANDS.replace('w:noHBand="0"', 'w:noHBand="1"'), borders=False), styles(tstyle('TS', vbands, '<w:tblStyleColBandSize w:val="2"/>')))
write('s05-vert-vs-horz-band', table(grid_rows(4, 4), grid=(1800,) * 4, style='TS', look=LOOK_BANDS, borders=False), styles(tstyle('TS', region('band1Vert', shd('0000FF')) + region('band1Horz', shd('FF0000')))))
first_row_border = region('firstRow', '<w:tcBorders><w:bottom w:val="single" w:sz="24" w:space="0" w:color="FF0000"/></w:tcBorders>')
style_all = '<w:tblBorders>' + ''.join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>' for s in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']) + '</w:tblBorders>'
direct_inside = '<w:tblBorders><w:insideH w:val="single" w:sz="4" w:space="0" w:color="00FF00"/></w:tblBorders>'
write('s06-direct-borders-vs-style-cell-borders', table(grid_rows(3, 3), style='TS', look=LOOK_ALL, borders=False, tblpr='').replace('<w:tblLayout', direct_inside + '<w:tblLayout'), styles(tstyle('TS', first_row_border, style_all)))


def bcell(text, tcb, w=2400):
    return cell(text, w, f'<w:tcBorders>{tcb}</w:tcBorders>')


def edge(side, val, sz, color):
    return f'<w:{side} w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'


conflict_rows = [
    row([bcell('weight', edge('right', 'single', 24, 'FF0000')), bcell('double', edge('left', 'double', 4, '0000FF'))]),
    row([bcell('equal w', edge('right', 'dashed', 8, 'FF0000')), bcell('single', edge('left', 'single', 8, '0000FF'))]),
    row([bcell('colour', edge('right', 'single', 12, 'FF0000')), bcell('blue', edge('left', 'single', 12, '0000FF'))]),
    row([bcell('nil', edge('right', 'nil', 0, 'auto')), bcell('single', edge('left', 'single', 12, '00FF00'))]),
    row([bcell('thin dbl', edge('right', 'single', 12, 'FF0000')), bcell('double6', edge('left', 'double', 6, '0000FF'))]),
    row([bcell('green', edge('right', 'single', 12, '00FF00')), bcell('red', edge('left', 'single', 12, 'FF0000'))]),
    row([bcell('none', edge('right', 'none', 0, 'auto')), bcell('table', '')]),
]
write('s07-border-conflicts', table(conflict_rows, grid=(2400, 2400)))
s08_styles = lambda normal_ppr: styles(tstyle('TS', '', ppr='<w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/>', rpr='<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:color w:val="FF0000"/>'), normal_ppr=normal_ppr, normal_rpr='<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>', defaults_ppr='<w:spacing w:after="200" w:line="276" w:lineRule="auto"/>')
s08_body = table(grid_rows(3, 3, 3120, 'quirk '), style='TS', look=LOOK_ALL) + p('after')
write('s08a-normal-equals-defaults', s08_body, s08_styles('<w:spacing w:after="200" w:line="276" w:lineRule="auto"/><w:jc w:val="left"/>'))
write('s08b-normal-differs', s08_body, s08_styles('<w:spacing w:after="100" w:line="360" w:lineRule="auto"/><w:jc w:val="right"/>'))
write('s08c-normal-empty', s08_body, s08_styles(''))
s09 = tstyle('TS', '', extra_tblpr='<w:jc w:val="left"/><w:tblInd w:w="720" w:type="dxa"/><w:tblCellMar><w:left w:w="360" w:type="dxa"/><w:right w:w="360" w:type="dxa"/></w:tblCellMar>')
write('s09-style-indent-margins', table(grid_rows(2, 3, 2400), grid=(2400,) * 3, style='TS'), styles(s09))
s10 = tstyle('TS', region('firstRow', shd('FF0000')), tcpr=shd('C0C0C0'))
s10_rows = [row([cell('a', 2400), cell('b', 2400), cell('c', 2400)]), row([cell('d', 2400), cell('green', 2400, shd('00FF00')), cell('e', 2400)]), row([cell('f', 2400), cell('auto', 2400, '<w:shd w:val="clear" w:color="auto" w:fill="auto"/>'), cell('nil', 2400, '<w:shd w:val="nil"/>')])]
write('s10-shading-precedence', table(s10_rows, grid=(2400,) * 3, style='TS', look=LOOK_ALL, borders=False), styles(s10))
s11 = tstyle('TS', region('firstRow', '<w:vAlign w:val="center"/>' + shd('FFC000')) + region('lastRow', '<w:vAlign w:val="bottom"/>'))
write('s11-conditional-valign', table([row([cell('top?', 2400), cell(['two', 'lines'], 2400), cell('x', 2400)], '<w:trHeight w:val="1440"/>'), row([cell('mid', 2400)] * 3), row([cell('bottom?', 2400), cell(['two', 'lines'], 2400), cell('x', 2400)], '<w:trHeight w:val="1440"/>')], grid=(2400,) * 3, style='TS', look=LOOK_ALL), styles(s11))
s12 = tstyle('TS', region('firstRow', '<w:tcMar><w:left w:w="720" w:type="dxa"/></w:tcMar>'), extra_tblpr='')
write('s12-conditional-cell-margins', table(grid_rows(2, 3, 2400), grid=(2400,) * 3, style='TS', look=LOOK_ALL), styles(s12))
s13 = tstyle('TS', region('wholeTable', shd('C0C0C0'), rpr='<w:b/>') + region('firstRow', shd('FF0000')))
write('s13-wholetable-region', table(grid_rows(3, 3, 2400), grid=(2400,) * 3, style='TS', look=LOOK_ALL, borders=False), styles(s13))
print('written', len(list(OUT.glob('*.docx'))))
# ---- batch 2 ----
LOOK_H = LOOK_BANDS.replace('w:noVBand="0"', 'w:noVBand="1"')
write('s14-band-no-size', table(grid_rows(4, 3), grid=(1800,) * 3, style='TS', look=LOOK_H, borders=False), styles(tstyle('TS', bands)))
write('s15-band-size-1', table(grid_rows(4, 3), grid=(1800,) * 3, style='TS', look=LOOK_H, borders=False), styles(tstyle('TS', bands, '<w:tblStyleRowBandSize w:val="1"/>')))
write('s16-both-bands-size-1', table(grid_rows(4, 4), grid=(1800,) * 4, style='TS', look=LOOK_BANDS, borders=False), styles(tstyle('TS', region('band1Vert', shd('0000FF')) + region('band1Horz', shd('FF0000')), '<w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/>')))
cond_tbl_borders = region('firstRow', tblpr='<w:tblBorders><w:bottom w:val="single" w:sz="24" w:space="0" w:color="FF0000"/><w:insideH w:val="single" w:sz="24" w:space="0" w:color="0000FF"/></w:tblBorders>')
write('s17-cond-tblborders-vs-direct', table(grid_rows(3, 3), grid=(1800,) * 3, style='TS', look=LOOK_ALL, borders=False).replace('<w:tblLayout', direct_inside + '<w:tblLayout'), styles(tstyle('TS', cond_tbl_borders, style_all)))
s18rows = [row([cell('c00', 1800), cell('blue', 1800, '<w:tcBorders><w:bottom w:val="single" w:sz="12" w:space="0" w:color="0000FF"/></w:tcBorders>'), cell('c02', 1800)])] + grid_rows(2, 3)[1:] + [row([cell('c20', 1800), cell('c21', 1800), cell('c22', 1800)])]
write('s18-direct-cell-vs-cond-cell', table(s18rows, grid=(1800,) * 3, style='TS', look=LOOK_ALL, borders=False).replace('<w:tblLayout', direct_inside + '<w:tblLayout'), styles(tstyle('TS', first_row_border, style_all)))
write('s19-normal-left-mode14', s08_body, s08_styles('<w:spacing w:after="200" w:line="276" w:lineRule="auto"/><w:jc w:val="left"/>'), settings('', 14))
s20_styles = styles(tstyle('TS', '', rpr='<w:sz w:val="32"/>', ppr='<w:jc w:val="center"/>'), normal_rpr='<w:sz w:val="22"/>')
write('s20-font-size-quirk-mode15', s08_body, s20_styles)
write('s21-font-size-quirk-mode14', s08_body, s20_styles, settings('', 14))
write('s22-style-jc-center', table(grid_rows(2, 3, 1800), grid=(1800,) * 3, style='TS'), styles(tstyle('TS', '', extra_tblpr='<w:jc w:val="center"/>')))
s23rows = [row([bcell('red4', edge('right', 'single', 4, 'FF0000'), 1800), cell('tbl', 1800)]), row([bcell('red24', edge('right', 'single', 24, 'FF0000'), 1800), cell('tbl', 1800)])]
tbl_dbl = '<w:tblBorders><w:insideV w:val="double" w:sz="12" w:space="0" w:color="0000FF"/></w:tblBorders>'
write('s23-cell-vs-table-insidev', table(s23rows, grid=(1800, 1800), borders=False).replace('<w:tblLayout', tbl_dbl + '<w:tblLayout'))
LOOK_FR = LOOK_ALL.replace('w:firstColumn="1"', 'w:firstColumn="0"')
write('s24-corner-needs-both-edges', table(grid_rows(3, 3), grid=(1800,) * 3, style='TS', look=LOOK_FR, borders=False), styles(tstyle('TS', corners)))
write('s25-tcw-vs-grid', table(grid_rows(2, 3, 1800), grid=(3120,) * 3))
write('s26-tcw-vs-grid-autofit', table(grid_rows(2, 3, 1800), grid=(3120,) * 3).replace('<w:tblLayout w:type="fixed"/>', ''))
s27_styles = styles(tstyle('TS', '', rpr='<w:sz w:val="32"/>', ppr='<w:jc w:val="center"/>'), normal_rpr='<w:sz w:val="22"/>').replace('<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang', '<w:sz w:val="20"/><w:szCs w:val="20"/><w:lang')
write('s27-size-quirk-mode14-defaults-differ', s08_body, s27_styles, settings('', 14))
write('s28-size-quirk-mode12-defaults-equal', s08_body, s20_styles, settings('', 12))
write('s29-size-quirk-mode15-defaults-differ', s08_body, s27_styles)
write('s30-size-quirk-mode12-defaults-differ', s08_body, s27_styles, settings('', 12))
s31_styles = styles(tstyle('TS', '', ppr='<w:jc w:val="center"/>'), normal_ppr='<w:jc w:val="left"/>', defaults_ppr='<w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="left"/>')
write('s31-jc-quirk-mode14-defaults-left', s08_body, s31_styles, settings('', 14))
write('s32-size-quirk-mode14-normal-12', s08_body, s27_styles.replace('<w:rPr><w:sz w:val="22"/></w:rPr></w:style>', '<w:rPr><w:sz w:val="24"/></w:rPr></w:style>'), settings('', 14))
write('s33-size-quirk-mode15-normal-12', s08_body, s27_styles.replace('<w:rPr><w:sz w:val="22"/></w:rPr></w:style>', '<w:rPr><w:sz w:val="24"/></w:rPr></w:style>'))
write('s34-size-quirk-mode14-normal-12-cs', s08_body, s27_styles.replace('<w:rPr><w:sz w:val="22"/></w:rPr></w:style>', '<w:rPr><w:sz w:val="24"/><w:szCs w:val="22"/></w:rPr></w:style>'), settings('', 14))
n12 = s27_styles.replace('<w:rPr><w:sz w:val="22"/></w:rPr></w:style>', '<w:rPr><w:sz w:val="24"/></w:rPr></w:style>')
OVR = lambda v: f'<w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="{v}"/>'
def settings_ovr(v, mode):
    return settings('', mode).replace('</w:compat>', OVR(v) + '</w:compat>')
write('s35-size-mode15-override-0', s08_body, n12, settings_ovr(0, 15))
write('s36-size-mode14-override-1', s08_body, n12, settings_ovr(1, 14))
write('s37-size-mode14-normal-10', s08_body, s27_styles.replace('<w:rPr><w:sz w:val="22"/></w:rPr></w:style>', '<w:rPr><w:sz w:val="20"/></w:rPr></w:style>'), settings('', 14))
write('s38-jc-mode15-override-0', s08_body, s31_styles, settings_ovr(0, 15))
write('s39-size-mode14-normal-inherits-12', s08_body, s27_styles.replace('<w:rPr><w:sz w:val="22"/></w:rPr></w:style>', '<w:rPr></w:rPr></w:style>').replace('<w:sz w:val="20"/><w:szCs w:val="20"/><w:lang', '<w:sz w:val="24"/><w:szCs w:val="24"/><w:lang'), settings('', 14))
s40_styles = n12.replace('<w:pPr></w:pPr><w:rPr><w:sz w:val="24"/></w:rPr></w:style>', '<w:pPr><w:jc w:val="left"/></w:pPr><w:rPr><w:sz w:val="24"/></w:rPr></w:style>', 1)
write('s40-quirk-no-settings', s08_body, s40_styles, 'NONE')
write('s41-quirk-no-mode', s08_body, s40_styles, f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings {W}><w:defaultTabStop w:val="720"/></w:settings>')
write('p30-cantsplit-fits-only-without-header', table([HEADER] + short_rows(10) + [row([long_cell(48), cell('side b'), cell('side c')], '<w:cantSplit/>')] + short_rows(5, 's')))
write('p31-exact-taller-than-page-with-header', table([HEADER] + short_rows(10) + [row([long_cell(60), cell('x'), cell('y')], '<w:trHeight w:val="14400" w:hRule="exact"/>')] + short_rows(5, 's')))
# tcW against tblGrid in fixed tables
write('w01-rows-differ', table([row([cell(f'a{j}', 1800) for j in range(3)]), row([cell(f'b{j}', 3120) for j in range(3)]), row([cell(f'c{j}', 2400) for j in range(3)])], grid=(3120,) * 3))
write('w02-tcw-auto', table([row([cell(f'a{j}', 0).replace('w:w="0" w:type="dxa"', 'w:w="0" w:type="auto"') for j in range(3)])], grid=(1800, 2400, 3000)))
write('w03-tcw-pct', table([row([cell(f'a{j}').replace('w:w="3120" w:type="dxa"', 'w:w="1000" w:type="pct"') for j in range(3)])], grid=(1800, 2400, 3000)))
write('w04-span', table([row([cell('a0', 1800), cell('a1', 1800), cell('a2', 1800)]), row([cell('b0', 4000, '<w:gridSpan w:val="2"/>'), cell('b1', 1000)])], grid=(3120,) * 3))
write('w05-tblw-dxa', table([row([cell(f'a{j}', 1800) for j in range(3)])], grid=(3120,) * 3).replace('<w:tblW w:w="0" w:type="auto"/>', '<w:tblW w:w="9360" w:type="dxa"/>'))
write('w06-mixed-missing', table([row([cell('a0', 1800), '<w:tc><w:tcPr/>' + p('a1') + '</w:tc>', cell('a2', 1800)])], grid=(3120,) * 3))
write('w07-autofit-tcw', table([row([cell(f'a{j}', 1800) for j in range(3)])], grid=(3120,) * 3).replace('<w:tblLayout w:type="fixed"/>', ''))
write('w08-vmerge-tcw', table([row([cell('a0', 1800, '<w:vMerge w:val="restart"/>'), cell('a1', 1800), cell('a2', 1800)]), row([cell('', 3000, '<w:vMerge/>'), cell('b1', 1800), cell('b2', 1800)])], grid=(3120,) * 3))
# Text inset against thick vertical borders, with and without cell margins
def inset_rows(margin):
    mar = f'<w:tcMar><w:left w:w="{margin}" w:type="dxa"/><w:right w:w="{margin}" w:type="dxa"/></w:tcMar>'
    out = []
    for val, sz in [('single', 4), ('single', 24), ('single', 48), ('double', 12), ('double', 24), ('thick', 36)]:
        b = edge('left', val, sz, '0000FF') + edge('right', val, sz, '0000FF')
        out.append(row([cell(f'{val}{sz}a', 2400, f'<w:tcBorders>{b}</w:tcBorders>{mar}'), cell(f'{val}{sz}b', 2400, f'<w:tcBorders>{b}</w:tcBorders>{mar}')]))
    return out
write('v01-inset-margin0', table(inset_rows(0), grid=(2400, 2400), borders=False))
write('v02-inset-margin60', table(inset_rows(60), grid=(2400, 2400), borders=False))
write('v03-inset-margin108', table(inset_rows(108), grid=(2400, 2400), borders=False))
def vmerge_rows(spans, lines, label='M'):
    out = []
    for i in range(1, spans + 1):
        first = cell([f'{label} line {k}' for k in range(1, lines + 1)], tcpr='<w:vMerge w:val="restart"/>') if i == 1 else cell('', tcpr='<w:vMerge/>')
        out.append(row([first, cell(f'v{i} b'), cell(f'v{i} c')]))
    return out
write('p32-vmerge-carry-and-grow', table(short_rows(42) + vmerge_rows(4, 25) + short_rows(3, 's')))
write('p33-vmerge-with-header', table([HEADER] + short_rows(41) + vmerge_rows(10, 5) + short_rows(3, 's')))
write('p34-vmerge-shaded-middle', table(short_rows(43) + [row([cell('x'), cell([f'N line {k}' for k in range(1, 9)], tcpr='<w:vMerge w:val="restart"/><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>'), cell('y')])] + [row([cell(f'w{i} a'), cell('', tcpr='<w:vMerge/><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>'), cell(f'w{i} c')]) for i in range(2, 7)] + short_rows(2, 's')))
# AutoFit tables whose longest words do not fit the text column
def wide_words(n, tcw=0, jc=''):
    def c(i):
        cl = cell(f'w{i} ' + 'x' * n, tcw if tcw else 0)
        return cl if tcw else cl.replace('w:w="0" w:type="dxa"', 'w:w="0" w:type="auto"')
    t = table([row([c(i) for i in range(3)])], grid=(3120,) * 3).replace('<w:tblLayout w:type="fixed"/>', '')
    return t.replace('<w:tblW w:w="0" w:type="auto"/>', '<w:tblW w:w="0" w:type="auto"/>' + (f'<w:jc w:val="{jc}"/>' if jc else ''))
write('q01-words-past-margin', wide_words(32))
write('q02-words-past-paper', wide_words(38))
write('q03-words-centred', wide_words(38, jc='center'))
write('q04-words-60-auto', wide_words(60))
write('q05-words-32-tcw', wide_words(32, 5000))
write('q06-words-25', wide_words(25))
write('q07-words-45', wide_words(45))
write('q08-words-tblw-dxa', wide_words(32).replace('<w:tblW w:w="0" w:type="auto"/>', '<w:tblW w:w="9360" w:type="dxa"/>'))
write('q09-words-tblw-dxa-tcw', wide_words(32, 3120).replace('<w:tblW w:w="0" w:type="auto"/>', '<w:tblW w:w="9360" w:type="dxa"/>'))
write('q10-words-tblw-pct', wide_words(32).replace('<w:tblW w:w="0" w:type="auto"/>', '<w:tblW w:w="5000" w:type="pct"/>'))
write('q11-words-tcw-3120', wide_words(32, 3120))
write('q12-eight-words', table([row([cell('Consectetur', 1134) for _ in range(8)])], grid=(1134,) * 8).replace('<w:tblLayout w:type="fixed"/>', ''))
write('q13-eight-words-tblw', table([row([cell('Consectetur', 1134) for _ in range(8)])], grid=(1134,) * 8).replace('<w:tblLayout w:type="fixed"/>', '').replace('<w:tblW w:w="0" w:type="auto"/>', '<w:tblW w:w="9072" w:type="dxa"/>'))
write('q14-eight-words-tblw-centre', table([row([cell('Consectetur', 1134) for _ in range(8)])], grid=(1134,) * 8).replace('<w:tblLayout w:type="fixed"/>', '').replace('<w:tblW w:w="0" w:type="auto"/>', '<w:tblW w:w="9072" w:type="dxa"/><w:jc w:val="center"/>'))
write('q15-eight-words-tblw-9360', table([row([cell('Consectetur', 1134) for _ in range(8)])], grid=(1134,) * 8).replace('<w:tblLayout w:type="fixed"/>', '').replace('<w:tblW w:w="0" w:type="auto"/>', '<w:tblW w:w="9360" w:type="dxa"/>'))
write('q16-words-38-tblw-dxa', wide_words(38).replace('<w:tblW w:w="0" w:type="auto"/>', '<w:tblW w:w="9360" w:type="dxa"/>'))
def autofit(rows, grid, tblw='<w:tblW w:w="0" w:type="auto"/>', post=''):
    return table(rows, grid=grid, post=post).replace('<w:tblLayout w:type="fixed"/>', '').replace('<w:tblW w:w="0" w:type="auto"/>', tblw)
def acell(text, extra=''):
    return cell(text, 0).replace('<w:tcW w:w="0" w:type="dxa"/>', '<w:tcW w:w="0" w:type="auto"/>' + extra)
wide_mar = '<w:tblCellMar><w:left w:w="720" w:type="dxa"/><w:right w:w="720" w:type="dxa"/></w:tblCellMar>'
write('q17-ratio-wide-margins', autofit([row([acell('x' * 90), acell('x' * 6)])], (4680, 4680), post=wide_mar))
write('q18-ratio-min-max', autofit([row([acell('x' * 60), acell('z' * 40 + ' yy' * 40)])], (4680, 4680)))
write('q19-ratio-plain', autofit([row([acell('x' * 90), acell('x' * 12)])], (4680, 4680)))
write('q20-nowrap-auto', autofit([row([acell('Lorem ipsum dolor sit amet consectetur ' * 2, '<w:noWrap/>'), acell('short')])], (4680, 4680)))
write('q21-nowrap-over', autofit([row([acell('Lorem ipsum dolor sit amet consectetur adipiscing ' + str(i), '<w:noWrap/>') for i in range(2)])], (4680, 4680)))
write('q22-nowrap-and-wrap-over', autofit([row([acell('Lorem ipsum dolor sit amet consectetur adipiscing elit sed do', '<w:noWrap/>'), acell('x' * 70)])], (4680, 4680)))
write('q23-ratio-thick', autofit([row([acell('x' * 90), acell('x' * 12)])], (4680, 4680)).replace(ALL_BORDERS, thick))
write('q24-ratio-no-borders', autofit([row([acell('x' * 90), acell('x' * 12)])], (4680, 4680)).replace(ALL_BORDERS, ''))
SHD = '<w:shd w:val="clear" w:color="auto" w:fill="FFC000"/>'
def shrows(tc_first, tc_cont='<w:vMerge/>'):
    return [row([cell('a1'), cell('m', tcpr='<w:vMerge w:val="restart"/>' + SHD + tc_first), cell('c1', tcpr=SHD)]),
            row([cell('a2', tcpr=SHD), cell('', tcpr=tc_cont + SHD), cell('c2')]),
            row([cell('span', tcpr='<w:gridSpan w:val="2"/>' + SHD).replace('w:w="3120"', 'w:w="6240"'), cell('c3', tcpr=SHD)])]
write('x01-shade-bordered', table(shrows('')))
write('x02-shade-borderless', table(shrows('')).replace(ALL_BORDERS, ''))
write('x03-shade-rotated', table(shrows('<w:textDirection w:val="btLr"/>', '<w:vMerge/><w:textDirection w:val="btLr"/>')))
write('x04-shade-rotated-borderless', table(shrows('<w:textDirection w:val="tbRl"/>', '<w:vMerge/><w:textDirection w:val="tbRl"/>')).replace(ALL_BORDERS, ''))
write('x05-shade-thick', table(shrows('')).replace(ALL_BORDERS, thick))
# percentage tcW in fixed tables
def pct_cells(vals, prefix='a'):
    return row([cell(f'{prefix}{j}').replace('w:w="3120" w:type="dxa"', f'w:w="{v}" w:type="pct"') for j, v in enumerate(vals)])
def pct_table(vals, tblw=None, grid=(1800, 2400, 3000), rows=None):
    t = table(rows or [pct_cells(vals)], grid=grid)
    return t.replace('<w:tblW w:w="0" w:type="auto"/>', tblw) if tblw else t
write('w10-pct-500', pct_table((500,) * 3))
write('w11-pct-2000', pct_table((2000,) * 3))
write('w12-pct-mixed', pct_table((500, 1000, 2500)))
write('w13-pct-tblw-dxa', pct_table((1000,) * 3, '<w:tblW w:w="7200" w:type="dxa"/>'))
write('w14-pct-tblw-pct', pct_table((1000,) * 3, '<w:tblW w:w="5000" w:type="pct"/>'))
write('w15-pct-tblw-pct-2500', pct_table((1000,) * 3, '<w:tblW w:w="2500" w:type="pct"/>'))
write('w16-pct-tblw-dxa-mixed', pct_table((500, 1000, 2500), '<w:tblW w:w="7200" w:type="dxa"/>'))
write('w17-pct-percent-sign', table([row([cell(f'a{j}').replace('w:w="3120" w:type="dxa"', 'w:w="20%" w:type="pct"') for j in range(3)])], grid=(1800, 2400, 3000)))
write('w18-pct-1667', pct_table((1667,) * 3))
write('w19-pct-one-col', pct_table((1000, 0, 0)).replace('w:w="0" w:type="pct"', 'w:w="2400" w:type="dxa"', 1).replace('w:w="0" w:type="pct"', 'w:w="3000" w:type="dxa"'))
write('w20-pct-5000-all', pct_table((5000,) * 3))
mar = lambda m: f'<w:tblCellMar><w:left w:w="{m}" w:type="dxa"/><w:right w:w="{m}" w:type="dxa"/></w:tblCellMar>'
write('w21-pct-100-mar0', table([pct_cells((5000,) * 3)], grid=(1800, 2400, 3000), post=mar(0)))
write('w22-pct-100-mar360', table([pct_cells((5000,) * 3)], grid=(1800, 2400, 3000), post=mar(360)))
write('w23-pct-10-mar360', table([pct_cells((500,) * 3)], grid=(1800, 2400, 3000), post=mar(360)))
write('w24-pct-100-noborders', pct_table((5000,) * 3).replace(ALL_BORDERS, ''))
write('w25-pct-two-rows', table([pct_cells((500, 1000, 2500)), pct_cells((2500, 1000, 500), 'b')], grid=(1800, 2400, 3000)))
write('w26-pct-sum-over', pct_table((2000, 2000, 2000), '<w:tblW w:w="7200" w:type="dxa"/>'))
write('w27-pct-and-dxa-sum-over', pct_table((3000, 3000, 0)).replace('w:w="0" w:type="pct"', 'w:w="2400" w:type="dxa"'))
# nested floating tables
LOREM = ' '.join(['lorem ipsum dolor sit amet consectetur adipiscing elit sed do eiusmod tempor'] * 6)
def nested_float(tblppr, outer=7200, inner=(1500, 1500), rows=3, after=LOREM, before='Intro text'):
    inner_t = table([row([cell(f'n{i}{c}', w) for c, w in zip('ab', inner)]) for i in range(1, rows + 1)], grid=inner, tblpr=f'<w:tblpPr {tblppr}/>')
    content = (p(before) if before else '') + inner_t + p(after)
    return table([row([cell(content, outer)])], grid=(outer,))
TP = 'w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin"'
write('n01-nested-float-beside', nested_float(TP + ' w:tblpY="1"'))
write('n02-nested-float-offset', nested_float(TP + ' w:tblpY="720"'))
write('n03-nested-float-right', nested_float('w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpXSpec="right" w:tblpY="1"'))
write('n04-nested-float-margin-bottom', nested_float('w:leftFromText="180" w:rightFromText="180" w:vertAnchor="margin" w:horzAnchor="margin" w:tblpYSpec="bottom"'))
write('n05-nested-float-margin-offset', nested_float('w:leftFromText="180" w:rightFromText="180" w:vertAnchor="margin" w:horzAnchor="margin" w:tblpY="1440"'))
write('n06-nested-float-narrow', nested_float(TP + ' w:tblpY="1"', outer=3400))
write('n07-nested-float-x-offset', nested_float(TP + ' w:tblpX="2000" w:tblpY="1"'))
write('n08-nested-float-page-center', nested_float('w:leftFromText="180" w:rightFromText="180" w:vertAnchor="page" w:horzAnchor="page" w:tblpXSpec="center" w:tblpYSpec="center"'))
