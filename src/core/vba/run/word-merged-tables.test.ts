import { expect, it } from 'vitest';
import { basicVbaModule, VbaHostObjects, VbaRunner, wordVbaHost, writerVbaHost } from './index';
import { channel } from './test-channel';
import type { WordTable } from './word-table-model';

const mark = '\r\u0007';
type Source = { text: string; columnSpan?: number; rowSpan?: number; continuation?: boolean };
const cell = (text: string) => ({ text });
const hidden = { text: '', continuation: true };
const vertical = [
	[{ text: 'A\rD', rowSpan: 2 }, cell('B'), cell('C')],
	[hidden, cell('E'), cell('F')],
];
const horizontal = [
	[{ text: 'A\rB', columnSpan: 2 }, cell('C')],
	[cell('D'), cell('E'), cell('F')],
];

async function run(source: Source[][], body: string, writer = false) {
	let text = '';
	const cells = source.map((row) => {
		const spans = row.map(({ text: value, ...props }) => {
			const start = text.length;
			text += value + mark;
			return { start, end: text.length, ...props };
		});
		text += mark;
		return spans;
	});
	const table: WordTable = { start: 0, end: text.length, rows: cells };
	text += '\r';
	const lines: string[] = [];
	const objects = new VbaHostObjects();
	const host = (writer ? writerVbaHost : wordVbaHost)({
		name: () => 'Document1',
		text: () => text,
		tables: () => [table],
		replaceText: () => {
			throw new Error('Unexpected edit');
		},
	})(objects);
	const runner = new VbaRunner({
		objects,
		start: channel,
		debug: (line) => lines.push(line.trim()),
	});
	try {
		const code =
			'Sub Main()\nDim t As Table\nSet t = ActiveDocument.Tables(1)\n' + body + '\nEnd Sub';
		const module = writer
			? basicVbaModule('Test', 'Option VBASupport 1\n' + code)
			: { name: 'Test', kind: 'standard' as const, source: code };
		expect((await runner.load({ ...host, modules: [module] })).diagnostics).toEqual([]);
		return { result: await runner.run('Test.Main'), lines };
	} finally {
		runner.dispose();
	}
}

it.each([
	[horizontal, 14, ['1,1:0-4', '1,2:4-6', '2,1:7-9', '2,2:9-11', '2,3:11-13']],
	[vertical, 15, ['1,1:0-4', '1,2:4-6', '1,3:6-8', '2,2:10-12', '2,3:12-14']],
] as const)(
	'matches merged Word cell offsets and physical indices in a 2×3 grid (%#)',
	async (rows, end, coords) => {
		expect(
			await run(
				rows,
				[
					'Dim c As Cell',
					'Debug.Print t.Uniform',
					'Debug.Print t.Range.End',
					'Debug.Print t.Rows.Count',
					'Debug.Print t.Columns.Count',
					'Debug.Print t.Range.Cells.Count',
					'For Each c In t.Range.Cells',
					'Debug.Print c.RowIndex & "," & c.ColumnIndex & ":" & c.Range.Start & "-" & c.Range.End',
					'Next c',
				].join('\n'),
			),
		).toMatchObject({
			result: { ok: true },
			lines: ['False', String(end), '2', '3', '5', ...coords],
		});
	},
);

it('distinguishes the continuation from an empty cell and blocks writes to the hidden marker', async () => {
	expect(
		await run(
			vertical,
			'Debug.Print ActiveDocument.Range(9,9).Cells.Count\nActiveDocument.Range(9,10).Text = "x"',
		),
	).toMatchObject({ lines: ['0'], result: { ok: false, error: { number: 4605 } } });
});

it.each([
	[[[hidden]], 4605],
	[[[{ text: 'X', rowSpan: 2 }], [cell('Y')]], 4605],
	[[[{ text: 'X', rowSpan: 2 }], [{ ...hidden, text: 'Y' }]], 4605],
	[[[{ text: 'X', columnSpan: 2 }], [cell('Y')]], 4605],
	[[[{ text: 'X', columnSpan: 65537 }]], 7],
	[[[{ text: 'X', rowSpan: 1.1 }]], 4605],
] satisfies [Source[][], number][])(
	'refuses ambiguous, malformed or oversized grids (%#)',
	async (rows, number) => {
		expect(await run(rows, 'Debug.Print t.Range.Text')).toMatchObject({
			result: { ok: false, error: { number } },
		});
	},
);

it('keeps unsupported merged Writer addressing unavailable', async () => {
	expect(
		await run(
			vertical,
			'Debug.Print ThisComponent.TextTables.getByIndex(0).getCellByName("A2").String',
			true,
		),
	).toMatchObject({ result: { ok: false, error: { number: 4605 } } });
});
