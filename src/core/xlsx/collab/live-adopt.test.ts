// A newer version of the file taken over by the open workbook: what is on screen, what a save
// writes, and what the user can still undo.
import { describe, expect, it } from 'vitest';
import { snapshotEqual } from '../../collab/merge-values';
import { parseAddress } from '../address';
import { getCell } from '../cells';
import { createEditSession } from '../edit';
import { inputText } from '../edit/context';
import type { AxisShift } from '../edit/range-math';
import type { EditSession } from '../edit/types';
import { calculateOnOpen, loadXlsx, saveXlsx } from '../index';
import type { Workbook } from '../model';
import { styleAt } from '../styles';
import { createWorkbook } from '../workbook';
import { adoptWorkbook, canAdopt } from './live-adopt';
import { mergeWorkbookSnapshots } from './merge-snapshots';

const at = (address: string) => parseAddress(address)!;
const type = (session: EditSession, address: string, text: string, sheet = 0) =>
	session.setCellInput(sheet, at(address).row, at(address).col, text);
const text = (workbook: Workbook, address: string, sheet = 0) =>
	inputText(getCell(workbook.sheets[sheet]!, at(address).row, at(address).col));
const value = (workbook: Workbook, address: string, sheet = 0) =>
	getCell(workbook.sheets[sheet]!, at(address).row, at(address).col)?.value ?? null;

/** A file with a few rows, a formula and a second sheet. */
async function file(fill?: (session: EditSession) => void) {
	const workbook = createWorkbook({ sheets: ['Plan', 'Notes'] });
	const session = createEditSession(workbook);
	['Name', 'Rent', 'Food', 'Travel', 'Total'].forEach((name, i) =>
		type(session, `A${i + 1}`, name),
	);
	['Sum', '100', '20', '3', '=SUM(B2:B4)'].forEach((name, i) => type(session, `B${i + 1}`, name));
	type(session, 'A1', '=Plan!B5', 1);
	fill?.(session);
	return saveXlsx(workbook);
}
const open = async (bytes: Uint8Array) => createEditSession(await loadXlsx(bytes));
/** `bytes` as somebody else saves them after `edit`. */
async function edited(bytes: Uint8Array, edit: (session: EditSession) => void) {
	const session = await open(bytes);
	edit(session);
	return saveXlsx(session.workbook);
}

/** The user's session on `base`, after `mine`, taking over what `theirs` saved. */
async function together(
	base: Uint8Array,
	mine: (session: EditSession) => void,
	theirs: (session: EditSession) => void,
) {
	const session = await open(base);
	mine(session);
	const remote = await edited(base, theirs);
	const merged = await mergeWorkbookSnapshots(base, await saveXlsx(session.workbook), remote);
	if (merged.status !== 'merged') throw new Error('The two versions conflict.');
	return { ...adopted(session, await loadXlsx(merged.bytes), true), bytes: merged.bytes };
}

/** The same once `mine` was stored, so `theirs` was made on top of it. */
async function afterwards(
	base: Uint8Array,
	mine: (session: EditSession) => void,
	theirs: (session: EditSession) => void,
) {
	const session = await open(base);
	mine(session);
	const bytes = await edited(await saveXlsx(session.workbook), theirs);
	return { ...adopted(session, await loadXlsx(bytes)), bytes };
}

function adopted(session: EditSession, next: Workbook, isCombined = false) {
	const shifts = new Map<string, readonly AxisShift[]>();
	adoptWorkbook(session, next, {
		isCombined,
		moved: (found) => found.forEach((list, { name }) => shifts.set(name, list)),
	});
	return { session, workbook: session.workbook, shifts };
}

/** Both read back alike, whatever the numbers of their formats are. */
async function expectSameFile(a: Uint8Array, b: Uint8Array) {
	const [x, y] = await Promise.all([loadXlsx(a), loadXlsx(b)]);
	for (const workbook of [x, y]) calculateOnOpen(workbook);
	const plain = (workbook: Workbook) =>
		workbook.sheets.map(({ rows, rowInfo, columns, view: _view, preserved, ...sheet }) => ({
			...sheet,
			// The source of the views tells which tab was in front.
			preserved: [...preserved].filter(([name]) => name !== 'source:sheetViews'),
			cells: [...rows]
				.sort(([r], [s]) => r - s)
				.flatMap(([row, cells]) =>
					[...cells]
						.sort(([c], [d]) => c - d)
						.map(([col, { styleId, ...cell }]) => [row, col, cell, styleAt(workbook, styleId)]),
				),
			heights: [...rowInfo].map(([row, { styleId, ...info }]) => [
				row,
				info,
				styleAt(workbook, styleId),
			]),
			widths: columns.map(({ styleId, ...column }) => [column, styleAt(workbook, styleId)]),
		}));
	expect(plain(x)).toEqual(plain(y));
	expect(x.definedNames).toEqual(y.definedNames);
	expect(snapshotEqual(x.slicers, y.slicers)).toBe(true);
	const media = ({ source }: Workbook) =>
		[...source!.parts.keys()].filter((name) => /media|chart|vba|customXml/u.test(name)).sort();
	expect(media(x)).toEqual(media(y));
}

describe('adoptWorkbook', () => {
	it('finds nothing to change in the file a save of the open workbook wrote', async () => {
		const session = await open(await file());
		type(session, 'C2', '1.5');
		type(session, 'C3', '=C2*2');
		type(session, 'C4', '2026-03-01');
		session.applyStyle(0, [{ start: at('A1'), end: at('C1') }], {
			font: { bold: true, color: { rgb: 'FF0000' } },
			fill: { type: 'pattern', pattern: 'solid', fgColor: { theme: 4 } },
			numFmt: '0.00',
			alignment: { horizontal: 'center', wrapText: true },
		});
		session.setBorders(0, { start: at('A1'), end: at('B4') }, 'all');
		session.setColumnWidth(0, [0, 1], 17.3);
		session.setRowHeight(0, [2], 31.7);
		session.setHidden(0, 'row', [6], true);
		const cells = [...session.workbook.sheets[0]!.rows.values()].flatMap((row) => [
			...row.values(),
		]);
		const labels: string[] = [];
		session.onChange((change) => labels.push(`${change.kind} ${change.structural}`));
		const next = await loadXlsx(await saveXlsx(session.workbook));
		adoptWorkbook(session, next);
		expect(
			[...session.workbook.sheets[0]!.rows.values()]
				.flatMap((row) => [...row.values()])
				.every((cell, i) => cell === cells[i]),
		).toBe(true);
		let steps = 0;
		while (session.undo()) steps++;
		expect(steps).toBe(8);
	});

	it('shows cells of others next to unsaved ones and calculates what depends on them', async () => {
		const base = await file();
		const { session, workbook, bytes } = await together(
			base,
			(mine) => type(mine, 'B2', '200'),
			(theirs) => type(theirs, 'B3', '50'),
		);
		expect([text(workbook, 'B2'), text(workbook, 'B3')]).toEqual(['200', '50']);
		expect(value(workbook, 'B5')).toBe(253);
		expect(value(workbook, 'A1', 1)).toBe(253);
		await expectSameFile(await saveXlsx(workbook), bytes);
		session.undo();
		expect([text(workbook, 'B2'), text(workbook, 'B3')]).toEqual(['100', '50']);
		expect(value(workbook, 'B5')).toBe(153);
		session.redo();
		expect(value(workbook, 'B5')).toBe(253);
		expect(session.canRedo()).toBe(false);
	});

	it('keeps the worksheets and the cells nobody changed as the same objects', async () => {
		const session = await open(await file());
		const [sheet] = session.workbook.sheets;
		const cell = getCell(sheet!, 0, 0);
		const next = await edited(await file(), (theirs) => type(theirs, 'B3', '50'));
		adoptWorkbook(session, await loadXlsx(next));
		expect(session.workbook.sheets[0]).toBe(sheet);
		expect(getCell(sheet!, 0, 0)).toBe(cell);
		expect(value(session.workbook, 'B3')).toBe(50);
	});

	it('moves the cells and undo steps with rows others inserted above', async () => {
		const { session, workbook, bytes, shifts } = await afterwards(
			await file(),
			(mine) => {
				type(mine, 'B3', '21');
				type(mine, 'C4', '=B4*2');
			},
			(theirs) => {
				theirs.insertRows(0, 1, 2);
				type(theirs, 'A2', 'Heating');
			},
		);
		expect(text(workbook, 'A2')).toBe('Heating');
		expect(text(workbook, 'C6')).toBe('=B6*2');
		expect(text(workbook, 'B7')).toBe('=SUM(B4:B6)');
		expect(shifts.get('Plan')).toEqual([{ axis: 'row', at: 1, count: 2 }]);
		await expectSameFile(await saveXlsx(workbook), bytes);
		session.undo();
		expect(text(workbook, 'C6')).toBe('');
		session.undo();
		expect(text(workbook, 'B5')).toBe('20');
		expect(session.canUndo()).toBe(false);
		expect(text(workbook, 'A2')).toBe('Heating');
		session.redo();
		session.redo();
		expect(text(workbook, 'C6')).toBe('=B6*2');
		await expectSameFile(await saveXlsx(workbook), bytes);
	});

	it('moves them with columns, and leaves out what others deleted', async () => {
		const { session, workbook, shifts } = await afterwards(
			await file(),
			(mine) => {
				type(mine, 'D2', 'mine');
				type(mine, 'D3', 'too');
			},
			(theirs) => {
				theirs.insertColumns(0, 1, 1);
				theirs.deleteRows(0, 3, 1);
			},
		);
		expect(shifts.get('Plan')).toEqual([
			{ axis: 'row', at: 3, count: -1 },
			{ axis: 'col', at: 1, count: 1 },
		]);
		expect([text(workbook, 'E2'), text(workbook, 'E3'), text(workbook, 'A4')]).toEqual([
			'mine',
			'too',
			'Total',
		]);
		session.undo();
		session.undo();
		expect([text(workbook, 'E2'), text(workbook, 'E3')]).toEqual(['', '']);
		expect(session.canUndo()).toBe(false);
	});

	it('drops the steps from the first one that others wrote over', async () => {
		const base = await file();
		const session = await open(base);
		type(session, 'A2', 'Flat');
		type(session, 'A3', 'Meals');
		type(session, 'A4', 'Trips');
		const next = await edited(await saveXlsx(session.workbook), (theirs) =>
			type(theirs, 'A3', 'Lunch'),
		);
		adoptWorkbook(session, await loadXlsx(next));
		session.undo();
		expect(text(session.workbook, 'A4')).toBe('Travel');
		expect(session.canUndo()).toBe(false);
		expect(text(session.workbook, 'A3')).toBe('Lunch');
	});

	it('takes back rows of the user where they are now, and nothing others wrote', async () => {
		const { session, workbook, bytes } = await afterwards(
			await file(),
			(mine) => {
				type(mine, 'B2', '101');
				mine.insertRows(0, 3, 1);
				type(mine, 'A4', 'Phone');
			},
			(theirs) => {
				type(theirs, 'C1', 'Paid');
				type(theirs, 'B5', '4');
			},
		);
		expect(text(workbook, 'A4')).toBe('Phone');
		expect([text(workbook, 'B5'), text(workbook, 'C1')]).toEqual(['4', 'Paid']);
		session.undo();
		expect(text(workbook, 'A4')).toBe('');
		session.undo();
		expect([text(workbook, 'A4'), text(workbook, 'B4')]).toEqual(['Travel', '4']);
		expect(text(workbook, 'B5')).toBe('=SUM(B2:B4)');
		session.undo();
		expect(text(workbook, 'B2')).toBe('100');
		expect(text(workbook, 'C1')).toBe('Paid');
		for (let i = 0; i < 3; i++) expect(session.redo()).toBe(true);
		await expectSameFile(await saveXlsx(workbook), bytes);
	});

	it('keeps an insertion through two versions and loses it once others write in it', async () => {
		const base = await file();
		const session = await open(base);
		session.insertRows(0, 1, 1);
		let next = await edited(await saveXlsx(session.workbook), (theirs) =>
			theirs.insertRows(0, 0, 1),
		);
		adoptWorkbook(session, await loadXlsx(next));
		next = await edited(next, (theirs) => type(theirs, 'C7', 'x'));
		adoptWorkbook(session, await loadXlsx(next));
		expect(session.canUndo()).toBe(true);
		session.undo();
		expect([2, 3, 4].map((row) => text(session.workbook, `A${row}`))).toEqual([
			'Name',
			'Rent',
			'Food',
		]);
		session.redo();
		next = await edited(next, (theirs) => type(theirs, 'A3', 'theirs'));
		adoptWorkbook(session, await loadXlsx(next));
		expect(session.canUndo()).toBe(false);
		expect(text(session.workbook, 'A3')).toBe('theirs');
	});

	it('follows sheets that others added, renamed, moved and removed', async () => {
		const { session, workbook, bytes } = await together(
			await file(),
			(mine) => type(mine, 'B2', '=B3+1', 1),
			(theirs) => {
				theirs.addSheet('New', 0);
				type(theirs, 'A1', 'hello', 0);
				theirs.renameSheet(1, 'Budget');
			},
		);
		expect(workbook.sheets.map(({ name }) => name)).toEqual(['New', 'Budget', 'Notes']);
		expect(text(workbook, 'A1', 2)).toBe('=Budget!B5');
		await expectSameFile(await saveXlsx(workbook), bytes);
		session.undo();
		expect(text(workbook, 'B2', 2)).toBe('');
		session.redo();
		expect(text(workbook, 'B2', 2)).toBe('=B3+1');
		const next = await edited(bytes, (theirs) => theirs.deleteSheet(2));
		adoptWorkbook(session, await loadXlsx(next));
		expect(workbook.sheets).toHaveLength(2);
		expect(session.canUndo()).toBe(false);
	});

	it('takes over formats, sizes, merges, names and notes', async () => {
		const { session, workbook, bytes } = await together(
			await file(),
			(mine) => {
				mine.setRowHeight(0, [1], 40);
				mine.applyStyle(0, [{ start: at('A2'), end: at('B2') }], { font: { italic: true } });
				mine.merge(0, { start: at('D1'), end: at('E1') }, 'merge');
			},
			(theirs) => {
				theirs.applyStyle(0, [{ start: at('A3'), end: at('A3') }], { font: { bold: true } });
				theirs.setRowHeight(0, [3], 50);
				theirs.setColumnWidth(0, [0], 30);
				theirs.setDefinedName({ name: 'Costs', formula: 'Plan!$B$2:$B$4' });
				theirs.setComment(0, at('C3'), 'check', 'Ann', false);
			},
		);
		const [sheet] = workbook.sheets;
		expect(sheet!.comments).toHaveLength(1);
		expect(workbook.definedNames.map(({ name }) => name)).toEqual(['Costs']);
		expect(sheet!.rowInfo.get(1)?.height).toBe(40);
		await expectSameFile(await saveXlsx(workbook), bytes);
		for (let i = 0; i < 3; i++) expect(session.undo()).toBe(true);
		expect(sheet!.merges).toEqual([]);
		expect(sheet!.rowInfo.get(1)?.height).not.toBe(40);
		expect(sheet!.rowInfo.get(3)?.height).toBe(50);
		expect(sheet!.columns[0]?.width).toBe(30);
		expect(styleAt(workbook, getCell(sheet!, 2, 0)?.styleId).font.bold).toBe(true);
		expect(styleAt(workbook, getCell(sheet!, 1, 0)?.styleId).font.italic).toBeFalsy();
	});

	it('keeps how the user looks at the sheet', async () => {
		const session = await open(await file());
		session.setViewState(0, { zoom: 150 });
		const { view } = session.workbook.sheets[0]!;
		view.selection = { active: at('B4'), ranges: [{ start: at('B4'), end: at('B5') }] };
		view.topLeft = at('A3');
		const next = await edited(await file(), (theirs) => {
			theirs.setFreeze(0, { rows: 1, cols: 0 });
			theirs.setViewState(0, { zoom: 70 });
			theirs.insertRows(0, 0, 3);
		});
		adoptWorkbook(session, await loadXlsx(next));
		expect(session.workbook.sheets[0]!.view).toMatchObject({
			zoom: 150,
			freeze: { rows: 4, cols: 0 },
			topLeft: at('A6'),
			selection: { active: at('B7'), ranges: [{ start: at('B7'), end: at('B8') }] },
		});
	});

	it('refuses what needs a session of its own before it changed anything', async () => {
		const session = await open(await file());
		const next = await loadXlsx(await file((theirs) => type(theirs, 'A1', 'other')));
		next.date1904 = true;
		expect(canAdopt(session.workbook, next)).toBe(false);
		expect(() => adoptWorkbook(session, next)).toThrow();
		expect(text(session.workbook, 'A1')).toBe('Name');
	});

	it('offers no undo that could reach a cell it was not made in', async () => {
		const names = ['alpha', 'beta', 'gamma', '', 'delta', 'echo'];
		const workbook = createWorkbook({ sheets: ['Plan'] });
		const start = createEditSession(workbook);
		names.forEach((name, i) => name && type(start, `A${i + 1}`, name));
		type(start, 'B4', 'note');
		const { session } = await together(
			await saveXlsx(workbook),
			(mine) => type(mine, 'B4', ''),
			(theirs) => {
				type(theirs, 'B3', 'theirs');
				theirs.insertRows(0, 4, 1);
			},
		);
		// Row 4 is empty now, and so is the row inserted beside it: nobody can tell them apart.
		while (session.undo());
		expect(text(session.workbook, 'B5')).toBe('');
		expect(text(session.workbook, 'B3')).toBe('theirs');
	});

	it('tells whether there is anything new to see', async () => {
		const base = await file();
		const session = await open(base);
		const titled = await edited(base, (theirs) =>
			theirs.setDocumentProperties({ keywords: 'budget' }),
		);
		expect(adoptWorkbook(session, await loadXlsx(titled))).toBe(false);
		expect(session.workbook.properties.keywords).toBe('budget');
		const typed = await edited(titled, (theirs) => type(theirs, 'B2', '7'));
		expect(adoptWorkbook(session, await loadXlsx(typed))).toBe(true);
	});
});
