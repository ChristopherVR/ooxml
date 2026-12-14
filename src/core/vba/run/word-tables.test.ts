import { expect, it } from 'vitest';
import { basicVbaModule, VbaHostObjects, VbaRunner, wordVbaHost, writerVbaHost } from './index';
import { channel } from './test-channel';

const mark = '\r\u0007';
const initial = 'Intro\r' + ['A', 'B', '', 'C', '', ''].join(mark) + mark + 'End\r';

async function run(
	body: string,
	options: { writer?: boolean; complex?: boolean; readOnly?: boolean } = {},
) {
	let text = initial;
	let selection = { start: 0, end: 0 };
	let revision = {};
	const objects = new VbaHostObjects();
	const lines: string[] = [];
	const host = (options.writer ? writerVbaHost : wordVbaHost)({
		name: () => 'Report',
		text: () => text,
		selection: () => selection,
		revision: () => revision,
		select: (next) => {
			selection = next;
		},
		tables: () => {
			const start = text.indexOf('\r') + 1;
			let pos = start;
			const cell = () => {
				const from = pos;
				pos = text.indexOf(mark, from) + 2;
				return { start: from, end: pos };
			};
			const row = () => {
				const cells = [cell(), cell()];
				pos += mark.length;
				return cells;
			};
			const rows = [row(), row()];
			return [{ start, end: pos, name: 'Report', ...(!options.complex ? { rows } : {}) }];
		},
		...(options.readOnly
			? {}
			: {
					replaceText: ({ start, end }: { start: number; end: number }, value: string) => {
						text = text.slice(0, start) + value + text.slice(end);
						revision = {};
						return start + value.length;
					},
				}),
	})(objects);
	const runner = new VbaRunner({
		objects,
		start: channel,
		debug: (line) => {
			lines.push(line.trim());
			if (line.trim() === 'invalidate') revision = {};
		},
	});
	try {
		const source = 'Sub Main()\n' + body + '\nEnd Sub';
		const module = options.writer
			? basicVbaModule('ReportMacro', 'Option VBASupport 1\n' + source)
			: { kind: 'standard' as const, name: 'ReportMacro', source };
		expect((await runner.load({ ...host, modules: [module] })).diagnostics).toEqual([]);
		const result = await runner.run('ReportMacro.Main');
		return { text, result, lines, selection };
	} finally {
		runner.dispose();
	}
}

it('uses one-based Word table, row and column collections and live cell ranges', async () => {
	const output = await run(
		'Dim t As Table, c As Cell, r As Range\n' +
			'Set t = ActiveDocument.Tables(1)\n' +
			'Set c = t.Columns.Last.Cells(2)\n' +
			'Set r = t.Cell(Row:=2, Column:=1).Range\n' +
			'Debug.Print ActiveDocument.Content.Tables.Count\n' +
			'Debug.Print t.Rows.Count\n' +
			'Debug.Print t.Columns.Count\n' +
			't.Rows.First.Cells(1).Range.Text = "Longer"\n' +
			'c.Range.InsertAfter "Z"\n' +
			'Debug.Print c.ColumnIndex\n' +
			'Debug.Print c.Previous.Row.Index\n' +
			'Debug.Print r.Text\n' +
			'Debug.Print t.Range.Cells.Count\n' +
			'For Each c In t.Range.Cells\n' +
			'Debug.Print c.Range.Text\nNext c',
	);
	expect(output).toMatchObject({
		result: { ok: true },
		text: initial.replace('A', 'Longer').replace('C' + mark + mark, 'C' + mark + 'Z' + mark),
		lines: [
			'1',
			'2',
			'2',
			'2',
			'2',
			'C' + mark,
			'4',
			'Longer' + mark,
			'B' + mark,
			'C' + mark,
			'Z' + mark,
		],
	});
});

it('moves the selection to a cell and types without deleting a marker', async () => {
	const output = await run(
		'Debug.Print Selection.Information(wdWithInTable)\n' +
			'ActiveDocument.Tables.First.Cell(1, 2).Select\n' +
			'Debug.Print Selection.Information(wdWithInTable)\n' +
			'Debug.Print Selection.Information(wdStartOfRangeColumnNumber)\n' +
			'Debug.Print Selection.Range.Information(wdEndOfRangeRowNumber)\n' +
			'Debug.Print Selection.Cells(1).RowIndex\n' +
			'Selection.TypeText "New"\n' +
			'Debug.Print Selection.Tables.Count',
	);
	expect(output).toMatchObject({
		result: { ok: true },
		text: initial.replace('B', 'New'),
		selection: { start: 12, end: 12 },
		lines: ['False', 'True', '2', '1', '1', '1'],
	});
});

it.each([
	['Debug.Print ActiveDocument.Tables(0).Range.Text', 5941, {}],
	['Debug.Print ActiveDocument.Tables(1).Cell(1,3).RowIndex', 5941, {}],
	['ActiveDocument.Tables(1).Range.Text = "x"', 4605, {}],
	['ActiveDocument.Tables(1).Cell(1,1).Range.Text = Chr(7)', 4605, {}],
	['ActiveDocument.Tables(1).Cell(1,1).Range.Text = "x"', 4605, { complex: true }],
	['ActiveDocument.Tables(1).Cell(1,1).Range.Text = "x"', 383, { readOnly: true }],
	[
		'Dim c As Cell\nSet c = ActiveDocument.Tables(1).Cell(1,1)\nDebug.Print "invalidate"\nc.Range.Text = "x"',
		5825,
		{},
	],
] as const)('blocks invalid Word table changes %s (%i)', async (body, number, options) => {
	expect(await run(body, options)).toMatchObject({
		text: initial,
		result: { ok: false, error: { number } },
	});
});

it('uses zero-based Writer positions and named cells in a shared story', async () => {
	const output = await run(
		'Dim ts As Object, t As Object, c As Object, names As Variant\n' +
			'Set ts = ThisComponent.getTextTables()\n' +
			'Debug.Print ts.hasByName("Report")\n' +
			'Debug.Print ts.getByName("Report").Name\n' +
			'Set t = ThisComponent.TextTables.getByIndex(0)\n' +
			'Debug.Print t.Rows.Count\n' +
			'Debug.Print t.getColumns().getCount()\n' +
			'names = t.getCellNames()\n' +
			'Debug.Print names(3)\n' +
			'Set c = t.getCellByName("B2")\n' +
			't.getCellByPosition(0, 0).Text.String = "Longer"\n' +
			'c.setString "Final"\n' +
			'Debug.Print c.getString()\n' +
			'Debug.Print ActiveDocument.Tables(1).Cell(2,2).Range.Text',
		{ writer: true },
	);
	expect(output).toMatchObject({
		result: { ok: true },
		lines: ['True', 'Report', '2', '2', 'B2', 'Final', 'Final' + mark],
		text: initial.replace('A', 'Longer').replace('C' + mark + mark, 'C' + mark + 'Final' + mark),
	});
});

it.each([
	['getCellByPosition(-1,0)', 9, {}],
	['getCellByName("B0")', 9, {}],
	['getCellByName("A2")', 70, { readOnly: true }],
	['getCellByName("A1")', 4605, { complex: true }],
] as const)('protects Writer cell access via %s', async (expr, number, options) => {
	const output = await run('ThisComponent.TextTables.getByIndex(0).' + expr + '.String = "new"', {
		...options,
		writer: true,
	});
	expect(output).toMatchObject({ text: initial, result: { ok: false, error: { number } } });
});

it('maps logical Word offsets across cell and row markers in both directions', async () => {
	const output = await run(
		'Dim t As Table, r As Range\n' +
			'Set t = ActiveDocument.Tables(1)\n' +
			'Debug.Print t.Range.Start\n' +
			'Debug.Print t.Range.End\n' +
			'Debug.Print t.Rows(1).Range.End\n' +
			'Debug.Print t.Rows(1).Range.Text\n' +
			'Debug.Print t.Cell(1, 2).Range.Start\n' +
			'Debug.Print t.Cell(1, 2).Range.End\n' +
			'Debug.Print t.Cell(2, 1).Range.Start\n' +
			'Debug.Print t.Cell(2, 2).Range.End\n' +
			'Debug.Print ActiveDocument.Range(8,10).Text\n' +
			'Selection.SetRange 11, 13\n' +
			'Debug.Print Selection.Start\n' +
			'Debug.Print Selection.End\n' +
			'Debug.Print Selection.Text\n' +
			'Set r = t.Cell(1,1).Range\n' +
			'r.InsertAfter "Z"\n' +
			'Debug.Print r.End\n' +
			'Debug.Print r.Text\n' +
			'r.SetRange 12, 14\n' +
			'r.End = r.End - 1\n' +
			'Debug.Print r.Text',
	);
	expect(output).toMatchObject({
		result: { ok: true },
		lines: [
			'6',
			'15',
			'11',
			'A' + mark + 'B' + mark + mark,
			'8',
			'10',
			'11',
			'14',
			'B' + mark,
			'11',
			'13',
			'C' + mark,
			'9',
			'AZ' + mark,
			'C',
		],
	});
});

it('retains the end-of-cell mark on the assigned Range.Text handle', async () => {
	const output = await run(
		'Dim r As Range\nSet r = ActiveDocument.Tables(1).Cell(1,1).Range\n' +
			'r.Text = "hello"\nDebug.Print r.End\nDebug.Print r.Text\nDebug.Print Len(ActiveDocument.Range(11,12).Text)',
	);
	expect(output).toMatchObject({ result: { ok: true }, lines: ['12', 'hello' + mark, '2'] });
});

it('matches partial range and row marker cell counts, including the following paragraph', async () => {
	const spans = [
		[0, 0],
		[0, 1],
		[0, 2],
		[0, 3],
		[0, 4],
		[0, 5],
		[0, 6],
		[0, 9],
		[0, 10],
		[1, 3],
		[2, 6],
		[4, 5],
		[5, 8],
		[9, 10],
	] as const;
	const body = spans
		.map(
			([start, end]) =>
				'Debug.Print ActiveDocument.Range(' + (start + 6) + ',' + (end + 6) + ').Cells.Count',
		)
		.join('\n');
	const output = await run(
		body +
			'\nDebug.Print ActiveDocument.Range(10,10).Information(wdAtEndOfRowMarker)\n' +
			'Debug.Print ActiveDocument.Tables(1).Rows(1).Range.Information(wdEndOfRangeRowNumber)\n' +
			'Selection.SetRange 8, 12\nDebug.Print Selection.Rows.Count\nDebug.Print Selection.Columns.Count\n' +
			'Debug.Print Selection.Rows.Last.Index\nDebug.Print Selection.Range.Columns(1).Index',
	);
	expect(output).toMatchObject({
		result: { ok: true },
		lines: [
			'1',
			'1',
			'1',
			'2',
			'2',
			'2',
			'3',
			'4',
			'1',
			'2',
			'2',
			'0',
			'2',
			'0',
			'True',
			'1',
			'2',
			'2',
			'2',
			'2',
		],
	});
});
