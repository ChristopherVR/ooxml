# Records what the table buttons of Word make of random tables with merged cells: Insert Left,
# Insert Right, Insert Above, Insert Below, Delete Columns, Delete Rows, and Split Cells.
#
#   python src/core/scripts/docx-word-table-edits.py <seed> <count> <out.json> [more|selected|widths]
#
# With `more` the tables also have rows that leave columns out, a right-to-left order and set
# widths. With `selected` a block of cells is selected before a row or column is inserted, and the
# file names the cells (`cells`: row and position in the row) that Word says are selected. With
# `widths` cells of one column in some of the rows are selected and `Cells.SetWidth` moves their border
# (`delta` twips, `ruler`: how the rest follows, a WdRulerStyle). The buttons are pressed through the documented `CommandBars.ExecuteMso`, with the cursor
# in one cell: `Selection.InsertColumns` and `InsertColumnsRight` of the object model number the
# cells of the first row instead and give other tables. Word is started, watched and closed as in
# docx-word-table-cases.py. Needs pywin32 and PyMuPDF.
import importlib
import json
import pathlib
import random
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile

cases = importlib.import_module('docx-word-table-cases')

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
SIDES = ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')
BUTTONS = {
    'colLeft': 'TableColumnsInsertLeft',
    'colRight': 'TableColumnsInsertRight',
    'colDelete': 'TableColumnsDelete',
    'rowAbove': 'TableRowsInsertAboveWord',
    'rowBelow': 'TableRowsInsertBelowWord',
    'rowDelete': 'TableRowsDelete',
}
ACTIONS = ['colLeft'] * 3 + ['colRight'] * 3 + ['colDelete'] * 3 + ['rowAbove', 'rowBelow', 'rowDelete', 'split']


def random_case(rnd, more):
    columns, height = rnd.randint(2, 5), rnd.randint(2, 4)
    equal = rnd.random() < 0.5
    grid = [1500] * columns if equal else [rnd.randint(6, 22) * 100 for _ in range(columns)]
    owner = [[None] * columns for _ in range(height)]
    cells = []
    for r in range(height):
        c = 0
        while c < columns:
            if owner[r][c] is not None:
                c += 1
                continue
            span = 1
            while c + span < columns and owner[r][c + span] is None and span < 3 and rnd.random() < 0.32:
                span += 1
            rows = 1
            while r + rows < height and rnd.random() < 0.25 and all(owner[r + rows][c + i] is None for i in range(span)):
                rows += 1
            for i in range(rows):
                for j in range(span):
                    owner[r + i][c + j] = len(cells)
            cells.append((r, c, span, rows))
            c += span
    table, index = [], {}
    for r in range(height):
        row, c = [], 0
        while c < columns:
            top, _, span, rows = cells[owner[r][c]]
            if r == top:
                index[owner[r][c]] = (r, len(row))
            row.append((f'{"ABCDE"[c]}{r + 1}' if r == top else '', span, '' if rows == 1 else '^' if r == top else '|'))
            c += span
        table.append(row)
    case = {}
    if more:
        case['rtl'] = rnd.random() < 0.25
        case['width'] = rnd.choice(['auto', 'auto', 'dxa', 'pct'])
        if rnd.random() < 0.4 and columns > 2:
            r, side = rnd.randrange(height), rnd.choice(['before', 'after'])
            cell = table[r][0 if side == 'before' else -1]
            if cell[2] == '' and len(table[r]) > 1:
                case['gap'] = [r, side, cell[1]]
    picked = rnd.randrange(len(cells))
    (r, i), action = index[picked], rnd.choice(ACTIONS)
    gap = case.get('gap')
    if gap and gap[0] == r:
        if gap[1] == 'before':
            i -= 1
        if i < 0 or i >= len(table[r]) - 1:
            r, i = next(((a, 0) for a in range(height) if a != r and table[a][0][2] != '|'), (r, 0))
    if gap and action == 'split':
        action = 'colLeft'
    if action == 'split':
        _, _, _, rows = cells[picked]
        case['arg'] = [1, rnd.choice([2, 3])] if rows == 1 else rnd.choice([[rows, 1], [1, 2], [rows, 2]])
        if rows == 1 and rnd.random() < 0.4:
            case['arg'] = [2, rnd.choice([1, 2])]
    if gap:
        table[gap[0]] = table[gap[0]][1:] if gap[1] == 'before' else table[gap[0]][:-1]
    return {**case, 'grid': grid, 'rows': table, 'row': r, 'index': i, 'action': action}


INSERTS = ('colLeft', 'colRight', 'rowAbove', 'rowBelow')


def selected_case(rnd):
    """A table with how many cells to the right and down the selection is extended."""
    while True:
        case = random_case(rnd, False)
        case['action'] = rnd.choice(INSERTS)
        case.pop('arg', None)
        rows, row, index = case['rows'], case['row'], case['index']
        across = rnd.randint(0, min(2, len(rows[row]) - 1 - index))
        down = rnd.randint(0, min(2, len(rows) - 1 - row))
        if across or down or rows[row][index][2]:
            return {**case, 'extend': [across, down]}


RULERS = {'table': 0, 'proportional': 1, 'neighbour': 2, 'even': 3}


def widths_case(rnd):
    """A table with some rows that have a cell on the same columns, and how far its border moves."""
    while True:
        case = random_case(rnd, False)
        rows, row, index = case['rows'], case['row'], case['index']
        place = lambda r, i: (sum(cell[1] for cell in rows[r][:i]), rows[r][i][1])
        below = 0
        while row + below + 1 < len(rows):
            same = [i for i in range(len(rows[row + below + 1])) if place(row + below + 1, i) == place(row, index)]
            if not same or rows[row + below + 1][same[0]][2]:
                break
            below += 1
        below = rnd.randint(0, below)
        if rows[row][index][2] or below + 1 == len(rows):
            continue
        case.pop('arg', None)
        case.update(action='width', ruler=rnd.choice(list(RULERS)), delta=rnd.choice([-1, 1]) * rnd.randint(4, 24) * 20)
        return {**case, 'width': rnd.choice(['auto', 'dxa', 'pct']), 'extend': [0, below]}


def select_block(word, cell, across, down):
    """Selects the cell and extends the block; returns the cells Word then has selected."""
    cell.Select()
    if across:
        word.Selection.MoveRight(1, across, 1)
    if down:
        word.Selection.MoveDown(5, down, 1)
    return [[picked.RowIndex - 1, picked.ColumnIndex - 1] for picked in word.Selection.Cells]


def body_of(case):
    grid, gap = case['grid'], case.get('gap')
    width = {'auto': '<w:tblW w:w="0" w:type="auto"/>', 'dxa': f'<w:tblW w:w="{sum(grid)}" w:type="dxa"/>', 'pct': '<w:tblW w:w="3500" w:type="pct"/>'}
    borders = ''.join(f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="FF0000"/>' for side in SIDES)
    out = f'<w:tbl><w:tblPr>{"<w:bidiVisual/>" if case.get("rtl") else ""}{width[case.get("width", "auto")]}<w:tblBorders>{borders}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>'
    out += ''.join(f'<w:gridCol w:w="{w}"/>' for w in grid) + '</w:tblGrid>'
    for r, row in enumerate(case['rows']):
        out += '<w:tr>'
        c = 0
        if gap and gap[0] == r:
            _, side, count = gap
            left_out = sum(grid[:count] if side == 'before' else grid[-count:])
            out += f'<w:trPr><w:grid{side.title()} w:val="{count}"/><w:w{side.title()} w:w="{left_out}" w:type="dxa"/></w:trPr>'
            c = count if side == 'before' else 0
        for text, span, merge in row:
            out += f'<w:tc><w:tcPr><w:tcW w:w="{sum(grid[c:c + span])}" w:type="dxa"/>'
            out += f'<w:gridSpan w:val="{span}"/>' if span > 1 else ''
            out += {'': '', '^': '<w:vMerge w:val="restart"/>', '|': '<w:vMerge/>'}[merge]
            out += f'</w:tcPr><w:p>{f"<w:r><w:t>{text}</w:t></w:r>" if text else ""}</w:p></w:tc>'
            c += span
        out += '</w:tr>'
    return out + '</w:tbl><w:p/>'


def line(cells, before=0):
    """A row as text: `text:span^` (`.` for no text, `^` starts a merge, `|` continues it), `(n)` for columns left out."""
    out = [f'({before})'] if before else []
    out += [f'{text or "."}{f":{span}" if span > 1 else ""}{merge}' for text, span, merge in cells]
    return ' '.join(out)


def saved_table(path):
    with zipfile.ZipFile(path) as package:
        table = ET.fromstring(package.read('word/document.xml')).find(f'{W}body/{W}tbl')
    if table is None:
        return None
    number = lambda parent, name: int(parent.find(W + name).get(W + 'val')) if parent is not None and parent.find(W + name) is not None else None
    rows = []
    for row in table.findall(W + 'tr'):
        cells = []
        for cell in row.findall(W + 'tc'):
            properties = cell.find(W + 'tcPr')
            merge = properties.find(W + 'vMerge')
            mark = '' if merge is None else '^' if merge.get(W + 'val') == 'restart' else '|'
            cells.append((''.join(t.text or '' for t in cell.iter(W + 't')), number(properties, 'gridSpan') or 1, mark))
        rows.append(line(cells, number(row.find(W + 'trPr'), 'gridBefore') or 0))
    grid = [int(column.get(W + 'w')) for column in table.find(W + 'tblGrid').findall(W + 'gridCol')]
    width = table.find(f'{W}tblPr/{W}tblW')
    return {'grid': grid, 'rows': rows, 'width': [int(width.get(W + 'w')), width.get(W + 'type')]}


def main():
    seed, count, target = int(sys.argv[1]), int(sys.argv[2]), pathlib.Path(sys.argv[3])
    rnd = random.Random(seed)
    mode = sys.argv[4] if len(sys.argv) > 4 else ''
    made = [selected_case(rnd) if mode == 'selected' else widths_case(rnd) if mode == 'widths' else random_case(rnd, mode == 'more') for _ in range(count)]
    word = cases.own_word()
    recorded = []
    try:
        with tempfile.TemporaryDirectory() as folder:
            source, result = pathlib.Path(folder, 'case.docx'), pathlib.Path(folder, 'result.docx')
            for case in made:
                cases.write_docx(source, body_of(case), 15, '')
                document = word.Documents.Open(str(source), False, True, False, Visible=False)
                error = False
                try:
                    cell = document.Tables(1).Cell(case['row'] + 1, case['index'] + 1)
                    if case['action'] == 'split':
                        cell.Split(*case['arg'])
                    elif 'extend' in case:
                        case['cells'] = select_block(word, cell, *case.pop('extend'))
                        if case['action'] == 'width':
                            word.Selection.Cells.SetWidth(cell.Width + case['delta'] / 20, RULERS[case['ruler']])
                        else:
                            word.CommandBars.ExecuteMso(BUTTONS[case['action']])
                    else:
                        cursor = cell.Range
                        cursor.Collapse(1)
                        cursor.Select()
                        word.CommandBars.ExecuteMso(BUTTONS[case['action']])
                except Exception:
                    error = True
                document.SaveAs2(str(result), 12, AddToRecentFiles=False)
                document.Close(0)
                gap = case.pop('gap', None)
                before = [line(row, gap[2] if gap and gap[:2] == [r, 'before'] else 0) for r, row in enumerate(case.pop('rows'))]
                if not case.get('rtl'):
                    case.pop('rtl', None)
                if case.get('width') == 'auto':
                    case.pop('width')
                after = 'refused' if error else saved_table(result)
                if 'ruler' not in case and isinstance(after, dict):
                    after.pop('width')
                recorded.append({'action': case.pop('action'), **case, 'before': before, 'after': after})
        build = word.Build
    finally:
        word.Quit(0)
    lines = ',\n'.join('\t\t' + json.dumps(case, separators=(', ', ': ')) for case in recorded)
    target.write_text(f'{{\n\t"wordBuild": "{build}",\n\t"seed": {seed},\n\t"cases": [\n{lines}\n\t]\n}}\n', encoding='utf-8', newline='\n')


if __name__ == '__main__':
    main()
