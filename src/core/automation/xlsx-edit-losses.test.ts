import type { CellRange } from '../xlsx/address';
import { createEditSession } from '../xlsx/edit/session';
import { getCell } from '../xlsx/cells';
import type { Workbook } from '../xlsx/model';
import { loadXlsx } from '../xlsx/read/load';
import { saveXlsx } from '../xlsx/write/save';
import { createXlsxFromSheets } from './outline';
import { reviewXlsxEdits } from './xlsx-edit-review';
import type { XlsxEdit } from './xlsx-edits';
import { applyXlsxProposal } from './xlsx-proposal';

const PNG = Uint8Array.from(
	atob(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
	),
	(char) => char.charCodeAt(0),
);
const range = (row: number, col: number, toRow: number, toCol: number): CellRange => ({
	start: { row, col },
	end: { row: toRow, col: toCol },
});
const at = (row: number, col: number, offset = 0) => ({
	row,
	col,
	rowOffset: offset,
	colOffset: offset,
});
type Session = ReturnType<typeof createEditSession>;

/** Five rows of a name and a number on sheet S, then what `edit` makes of them. */
async function book(edit: (session: Session, workbook: Workbook) => void) {
	const rows = [['h', 'v'], ...[1, 2, 3, 4].map((n) => [`r${n}`, n])];
	const workbook = await loadXlsx(await createXlsxFromSheets([{ name: 'S', rows }]));
	edit(createEditSession(workbook), workbook);
	return saveXlsx(workbook);
}
const stepsOf = async (bytes: Uint8Array, ...edits: XlsxEdit[]) =>
	(await reviewXlsxEdits(bytes, edits)).steps;
const del = (row: number, count: number): XlsxEdit => ({ op: 'deleteRows', sheet: 0, row, count });
const type = (...cells: [string, string][]): XlsxEdit => ({
	op: 'setCells',
	sheet: 0,
	cells: cells.map(([address, input]) => ({ address, input })),
});

describe('drawings', () => {
	test('a picture and a chart on deleted rows or columns are lost; a larger one is not', async () => {
		const bytes = await book((session) => {
			session.addImage(0, PNG, 'image/png', { from: at(1, 3, 50_000), to: at(3, 4, 50_000) });
			session.addChart(0, {
				anchor: { from: at(1, 6), to: at(3, 9) },
				chartType: 'column',
				showLegend: false,
				series: [{ valuesRef: 'S!$B$5', categories: [], values: [] }],
			});
			session.addImage(0, PNG, 'image/png', { from: at(1, 11), to: at(9, 12) });
		});
		expect((await stepsOf(bytes, del(2, 3)))[0]!.lostDrawings).toBe(2);
		expect((await stepsOf(bytes, del(2, 1)))[0]!.lostDrawings).toBe(0);
		const columns: XlsxEdit = { op: 'deleteColumns', sheet: 0, column: 'D', count: 2 };
		expect((await stepsOf(bytes, columns))[0]!.lostDrawings).toBe(1);
	});

	test('a picture with a size of its own keeps it', async () => {
		const bytes = await book((session) =>
			session.addImage(0, PNG, 'image/png', { from: at(1, 3), ext: { cx: 500_000, cy: 500_000 } }),
		);
		expect((await stepsOf(bytes, del(2, 3)))[0]!.lostDrawings).toBe(0);
	});

	test('chart series that lose their cells are counted', async () => {
		const bytes = await book((session) =>
			session.addChart(0, {
				anchor: { from: at(0, 6), to: at(9, 12) },
				chartType: 'column',
				showLegend: false,
				series: [
					{ valuesRef: 'S!$B$2:$B$3', categoriesRef: 'S!$A$2:$A$3', categories: [], values: [] },
					{ valuesRef: 'S!$B$3:$B$5', categories: [], values: [] },
				],
			}),
		);
		expect((await stepsOf(bytes, del(2, 2)))[0]!.brokenSeries).toBe(1);
		expect((await stepsOf(bytes, del(2, 1)))[0]!.brokenSeries).toBe(0);
	});
});

test('a name broken on its sheet is told from the one of the workbook', async () => {
	const bytes = await book((session) => {
		session.setDefinedName({ name: 'N', formula: 'S!$A$2' });
		session.setDefinedName({ name: 'N', formula: 'S!$A$3', localSheet: 0 });
	});
	const steps = await stepsOf(bytes, del(2, 1), del(2, 1));
	expect(steps.map((step) => step.brokenNames)).toEqual([['N'], ['S!N']]);
});

test('a picture in a cell is named as one', async () => {
	const bytes = await book((session) => session.addCellPicture(0, { row: 1, col: 2 }, PNG, 'logo'));
	const [step] = await stepsOf(bytes, { op: 'clear', sheet: 0, range: 'C2' });
	expect(step!.lost).toMatchObject([{ address: 'C2', picture: true, text: '' }]);
});

test('clearing formats says how many merged cells it splits', async () => {
	const bytes = await book((session) => session.merge(0, range(1, 2, 1, 4), 'merge'));
	const formats: XlsxEdit = { op: 'clear', sheet: 0, range: 'C1:C3', what: 'formats' };
	expect((await stepsOf(bytes, formats))[0]!.splitMerges).toBe(1);
	expect((await stepsOf(bytes, { ...formats, range: 'A1:B3' }))[0]!.splitMerges).toBe(0);
});

describe('what the cells hold in the end', () => {
	const table = () => book((session) => session.createTable(0, range(0, 0, 4, 1), true));

	test('a table header typed twice or emptied', async () => {
		const bytes = await table();
		const { steps, proposal } = await reviewXlsxEdits(bytes, [type(['B1', 'h'], ['B2', '7'])]);
		expect(steps[0]!.results).toMatchObject([{ address: 'B1', text: 'h2' }]);
		const saved = await loadXlsx((await applyXlsxProposal(bytes, proposal)).bytes);
		expect(getCell(saved.sheets[0]!, 0, 1)?.value).toBe(steps[0]!.results[0]!.value);

		const emptied = await reviewXlsxEdits(bytes, [type(['A1', ''])]);
		expect(emptied.steps[0]!.results).toMatchObject([{ address: 'A1', text: 'h' }]);
		const kept = await loadXlsx((await applyXlsxProposal(bytes, emptied.proposal)).bytes);
		expect(getCell(kept.sheets[0]!, 0, 0)?.value).toBe('h');

		const [clear] = await stepsOf(bytes, { op: 'clear', sheet: 0, range: 'A1:A2' });
		expect(clear!.results).toMatchObject([{ address: 'A1', text: 'h' }]);
		expect(clear).toMatchObject({ lostCount: 1, lost: [{ address: 'A2' }] });
	});

	test('a cleared cell that an array formula fills again', async () => {
		const bytes = await book((session) => session.setCellInput(0, 0, 3, '=B2:B4*2'));
		const steps = await stepsOf(
			bytes,
			{ op: 'clear', sheet: 0, range: 'D2:E2' },
			{ op: 'insertColumns', sheet: 0, column: 'A', count: 1 },
		);
		expect(steps[0]).toMatchObject({
			results: [{ address: 'D2', value: 4 }],
			resultCount: 1,
			lostCount: 0,
		});
		const [all] = await stepsOf(bytes, { op: 'clear', sheet: 0, range: 'D1:D3' });
		expect(all).toMatchObject({ results: [], lostCount: 3 });
	});

	test('ordinary typing, numbers, formulas and cells typed over later are as typed', async () => {
		const steps = await stepsOf(
			await table(),
			type(['A2', "'007"], ['B2', '15%'], ['B3', '=1+1'], ['C1', ' text '], ['A1', 'v']),
			type(['A1', 'Name']),
		);
		expect(steps.map((step) => step.results)).toEqual([[], []]);
	});

	test('a cell under a merge does not show', async () => {
		const bytes = await book((session) => session.merge(0, range(6, 0, 6, 2), 'merge'));
		const typed = type(['A7', 'shown'], ['B7', 'hidden']);
		expect((await stepsOf(bytes, typed))[0]!.covered).toEqual(['B7']);
		const split: XlsxEdit = { op: 'unmerge', sheet: 0, range: 'A7:C7' };
		expect((await stepsOf(bytes, split, typed))[1]!.covered).toEqual([]);
	});
});

test('the cells the edits name leave the room for the other differences', async () => {
	const rows = Array.from({ length: 30 }, (_, i) => [i + 1, '=$C$1*2']);
	const bytes = await createXlsxFromSheets([{ name: 'S', rows }]);
	const edits: XlsxEdit[] = [{ op: 'clear', sheet: 0, range: 'A1:A30' }, type(['C1', '2'])];
	const review = await reviewXlsxEdits(bytes, edits, { maxDifferences: 30 });
	expect(review.effects).toHaveLength(30);
	expect(review.truncated).toBe(false);
	const cut = await reviewXlsxEdits(bytes, edits, { maxDifferences: 10 });
	expect(cut.effects).toHaveLength(10);
	expect(cut.truncated).toBe(true);
});

test('a name cannot be that of a table', async () => {
	const bytes = await book((session) => session.createTable(0, range(0, 0, 4, 1), true));
	await expect(
		reviewXlsxEdits(bytes, [{ op: 'setName', name: 'TABLE1', formula: 'S!$A$1' }]),
	).rejects.toThrow('Edit 1: A table is already named TABLE1');
});
