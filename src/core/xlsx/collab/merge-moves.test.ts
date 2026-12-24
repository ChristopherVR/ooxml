import { describe, expect, it } from 'vitest';
import { deleteCell, getCell, putCell } from '../cells';
import { createEditSession } from '../edit/session';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/load';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/save';
import { mergeWorkbookSnapshots } from './merge-snapshots';

type Edit = (book: Workbook) => void;
type Session = ReturnType<typeof createEditSession>;

const sheetOf = (book: Workbook) => book.sheets[0]!;
const type =
	(row: number, col: number, value: string | number, formula?: string): Edit =>
	(book) => {
		const styleId = getCell(sheetOf(book), row, col)?.styleId;
		putCell(sheetOf(book), row, col, {
			value,
			...(formula ? { formula } : {}),
			...(styleId ? { styleId } : {}),
		});
	};
const table =
	(...rows: (string | number)[][]): Edit =>
	(book) =>
		rows.forEach((cells, row) =>
			cells.forEach((value, col) => value !== '' && type(row, col, value)(book)),
		);
const all =
	(...edits: Edit[]): Edit =>
	(book) =>
		edits.forEach((edit) => edit(book));
const session =
	(edit: (session: Session) => void): Edit =>
	(book) => {
		const own = createEditSession(book, { recalc: false });
		edit(own);
	};
const bold =
	(row: number, col: number): Edit =>
	(book) => {
		const style = structuredClone(book.styles[0]!);
		style.font.bold = true;
		book.styles.push(style);
		const cell = getCell(sheetOf(book), row, col);
		putCell(sheetOf(book), row, col, {
			...(cell ?? { value: null }),
			styleId: book.styles.length - 1,
		});
	};
const note =
	(row: number, col: number, text = 'note'): Edit =>
	(book) =>
		sheetOf(book).comments.push({ address: { row, col }, author: 'A', text });
const height =
	(row: number, size = 40): Edit =>
	(book) =>
		sheetOf(book).rowInfo.set(row, { height: size, customHeight: true });
const width =
	(col: number, size = 30): Edit =>
	(book) =>
		sheetOf(book).columns.push({ min: col, max: col, width: size, customWidth: true });

/** Merges both ways round, which must agree, and gives the merged workbook or none. */
async function merge(
	start: Edit,
	mine: Edit,
	theirs: Edit,
	/** Cells that one version filled after everything else, which stay whatever is chosen. */
	appended: readonly string[] = [],
): Promise<Workbook | undefined> {
	const book = createWorkbook();
	start(book);
	const base = await saveXlsx(book);
	const [a, b] = await Promise.all(
		[mine, theirs].map(async (edit) => {
			const copy = await loadXlsx(base);
			edit(copy);
			return saveXlsx(copy);
		}),
	);
	const results = [
		await mergeWorkbookSnapshots(base, a!, b!),
		await mergeWorkbookSnapshots(base, b!, a!),
	];
	expect(results[1]!.status).toBe(results[0]!.status);
	const [result] = results;
	if (result!.status === 'merged') return loadXlsx(result!.bytes);
	await expectChoices([base, a!, b!], appended);
	return undefined;
}

/** Every value and formula, note, row height, link and name of the first sheet, by its place. */
function contents(book: Workbook): string[] {
	const sheet = sheetOf(book);
	const out: string[] = [];
	for (const [row, cells] of sheet.rows)
		for (const [col, cell] of cells)
			if (cell.formula !== undefined || cell.value !== null)
				out.push(`${row},${col}: ${cell.formula ?? String(cell.value)}`);
	for (const { address, text } of sheet.comments)
		out.push(`${address.row},${address.col}! ${text}`);
	for (const { range } of sheet.hyperlinks) out.push(`link ${JSON.stringify(range)}`);
	for (const range of sheet.merges) out.push(`merge ${JSON.stringify(range)}`);
	for (const { name, formula } of book.definedNames) out.push(`${name}=${formula}`);
	for (const other of book.sheets.slice(1))
		for (const [row, cells] of other.rows)
			for (const [col, cell] of cells)
				out.push(`${other.name} ${row},${col}: ${cell.formula ?? ''}`);
	return out.sort();
}

/**
 * Each side of the overlaps leads to a file. The moved lines with all that depends on them are one
 * decision, so with nothing else in the versions the result is that version as it was.
 */
async function expectChoices(
	files: readonly [Uint8Array, Uint8Array, Uint8Array],
	appended: readonly string[],
) {
	const result = await mergeWorkbookSnapshots(...files);
	const overlaps = result.status === 'unresolved' ? result.overlaps : undefined;
	expect(overlaps, JSON.stringify(result)).toBeDefined();
	expect(overlaps!.map(({ place }) => place.at(-1)!.kind)).not.toContain('document');
	for (const [at, side] of (['mine', 'theirs'] as const).entries()) {
		const choices = Object.fromEntries(overlaps!.map(({ id }) => [id, side]));
		const chosen = await mergeWorkbookSnapshots(...files, { choices });
		if (chosen.status !== 'merged') throw new Error(JSON.stringify(chosen));
		expect(contents(await loadXlsx(chosen.bytes)), side).toEqual(
			[...new Set([...contents(await loadXlsx(files[at + 1]!)), ...appended])].sort(),
		);
	}
}
const values = (book: Workbook | undefined, row: number, cols = 4) => {
	expect(book, 'merged').toBeDefined();
	return Array.from({ length: cols }, (_, col) => getCell(sheetOf(book!), row, col)?.value ?? null);
};

const people = table(['Ann', 1], ['Bob', 2], ['Cid', 3], ['Dee', 4], ['Eve', 5]);
const insertRow = session((own) => {
	own.insertRows(0, 3, 1);
	type(3, 0, 'New')(own.workbook);
	type(3, 1, 9)(own.workbook);
});
const deleteRow = session((own) => own.deleteRows(0, 1, 1));
const sortRows = session((own) =>
	own.sort(
		0,
		{ start: { row: 0, col: 0 }, end: { row: 4, col: 1 } },
		[{ col: 1, descending: true }],
		false,
	),
);
const wide = table(
	['Name', 'Qty', 'Price', 'City'],
	['Ann', 1, 10, 'Rome'],
	['Bob', 2, 20, 'Oslo'],
);
const insertColumn = session((own) => {
	own.insertColumns(0, 1, 1);
	type(0, 1, 'New')(own.workbook);
});
const deleteColumn = session((own) => own.deleteColumns(0, 1, 1));
const sortColumns = session((own) =>
	own.sort(
		0,
		{ start: { row: 0, col: 1 }, end: { row: 2, col: 3 } },
		[{ col: 0, descending: false }],
		false,
		{ leftToRight: true },
	),
);

describe('merging a change to rows and columns that the other version moved', () => {
	const rowEdits: [string, Edit][] = [
		['a value', type(4, 2, 'note for Eve')],
		['a changed value', type(4, 1, 50)],
		['a cleared value', (book) => deleteCell(sheetOf(book), 4, 1)],
		['a format', bold(4, 0)],
		['a note', note(4, 0)],
		['a row height', height(4)],
		[
			'a link',
			(book) =>
				sheetOf(book).hyperlinks.push({
					range: { start: { row: 4, col: 0 }, end: { row: 4, col: 0 } },
					target: 'https://example.com/',
				}),
		],
		[
			'a merge',
			(book) => sheetOf(book).merges.push({ start: { row: 4, col: 2 }, end: { row: 4, col: 3 } }),
		],
		['a formula elsewhere that names it', type(0, 5, 5, 'B5*2')],
		['a total elsewhere that includes it', type(0, 5, 15, 'SUM(B1:B4)')],
	];
	describe.each([
		['inserted', insertRow],
		['deleted', deleteRow],
		['sorted', sortRows],
	])('rows were %s', (_what, move) => {
		it.each(rowEdits)('asks for %s', async (_kind, edit) => {
			expect(await merge(people, move, edit)).toBeUndefined();
		});
	});

	const columnEdits: [string, Edit][] = [
		['a value', type(3, 3, 'note for City')],
		['a changed value', type(1, 3, 'Paris')],
		['a format', bold(1, 3)],
		['a note', note(1, 3)],
		['a column width', width(3)],
		['a formula elsewhere that names it', type(9, 0, 0, 'LEN(D2)')],
	];
	describe.each([
		['inserted', insertColumn],
		['deleted', deleteColumn],
		['sorted', sortColumns],
	])('columns were %s', (_what, move) => {
		it.each(columnEdits)('asks for %s', async (_kind, edit) => {
			expect(await merge(wide, move, edit)).toBeUndefined();
		});
	});

	it.each<[string, Edit, Edit, Edit]>([
		[
			'the row was deleted at the end',
			people,
			session((own) => own.deleteRows(0, 4, 1)),
			type(4, 2, 'x'),
		],
		[
			'the row was replaced by another item',
			people,
			all(type(3, 0, 'New'), type(3, 1, 9)),
			type(3, 2, 'for Dee'),
		],
		[
			'an empty row was inserted',
			people,
			session((own) => own.insertRows(0, 3, 1)),
			type(4, 2, 'x'),
		],
		['a row was appended where one moved to', people, insertRow, type(5, 2, 'x')],
		[
			'rows were inserted among equal ones',
			table([1], [1], [2], [2], [3], [3]),
			session((own) => {
				own.insertRows(0, 0, 1);
				type(0, 0, 0)(own.workbook);
			}),
			type(3, 1, 'second 2'),
		],
		[
			'numbers were renumbered beside the moved names',
			table([1, 'Ann'], [2, 'Bob'], [3, 'Cid']),
			all(type(1, 1, 'New'), type(2, 1, 'Bob'), table(['', ''], ['', ''], ['', ''], [4, 'Cid'])),
			type(2, 2, 'for Cid'),
		],
		[
			'only some of the columns were sorted',
			table(['Ann', 1, 'x', 'y', 'z'], ['Bob', 2, 'x', 'y', 'z'], ['Cid', 3, 'x', 'y', 'z']),
			table(['Cid', 3], ['Bob', 2], ['Ann', 1]),
			type(2, 5, 'for Cid'),
		],
		[
			'one of two tables side by side was sorted',
			table(
				['Open', 1, '', '', 'Rome', 7],
				['Done', 2, '', '', 'Oslo', 8],
				['Open', 3, '', '', 'Bern', 9],
				['Done', 4, '', '', 'Kyiv', 6],
			),
			table(['Done', 2], ['Done', 4], ['Open', 1], ['Open', 3]),
			type(1, 2, 'for 2'),
		],
		[
			'a value was cleared where a blank moved to',
			table(['Ann', 1], ['Bob', 2], ['Cid', '', 'x'], ['Dee', 4]),
			insertRow,
			(book) => deleteCell(sheetOf(book), 3, 1),
		],
		[
			'only notes show the shift',
			all(note(1, 0, 'first'), note(3, 0, 'second')),
			(book) => {
				sheetOf(book).comments = [];
				all(note(2, 0, 'first'), note(4, 0, 'second'))(book);
			},
			type(3, 1, 'for second'),
		],
		[
			'only sizes show the shift',
			all(table([1], [1], [1], [1]), height(1, 50)),
			(book) => {
				sheetOf(book).rowInfo.delete(1);
				all(height(2, 50), type(4, 0, 1))(book);
			},
			type(1, 1, 'for the tall row'),
		],
	])('asks when %s', async (what, start, move, edit) => {
		const appended = what === 'only sizes show the shift' ? ['4,0: 1'] : [];
		expect(await merge(start, move, edit, appended)).toBeUndefined();
	});

	it('asks when a formula of another sheet or a defined name refers to a moved row', async () => {
		const start = all(people, (book) => {
			const extra = createWorkbook().sheets[0]!;
			book.sheets.push({ ...extra, name: 'Other', sheetId: 7 });
		});
		const formula: Edit = (book) =>
			putCell(book.sheets[1]!, 0, 0, { value: 5, formula: 'Sheet1!B5' });
		expect(await merge(start, insertRow, formula)).toBeUndefined();
		const name: Edit = (book) =>
			book.definedNames.push({ name: 'EveAmount', formula: 'Sheet1!$B$5' });
		expect(await merge(start, insertRow, name)).toBeUndefined();
		// The same cells of the sheet that nobody moved.
		const other: Edit = (book) => putCell(book.sheets[1]!, 4, 2, { value: 'x' });
		expect((await merge(start, insertRow, other))!.sheets[1]!.rows.get(4)?.get(2)?.value).toBe('x');
	});
});

describe('merging changes that leave moved content alone', () => {
	it('keeps an edit above an inserted row and a formula that names only rows above it', async () => {
		const book = await merge(people, insertRow, all(type(1, 2, 'for Bob'), type(0, 3, 3, 'B1+B2')));
		expect(values(book, 1)).toEqual(['Bob', 2, 'for Bob', null]);
		expect(getCell(sheetOf(book!), 0, 3)?.formula).toBe('B1+B2');
		expect(values(book, 3)).toEqual(['New', 9, null, null]);
		expect(values(book, 5)).toEqual(['Eve', 5, null, null]);
	});
	it('keeps an edit left of an inserted column, and a width when only rows moved', async () => {
		expect(values(await merge(wide, insertColumn, type(1, 0, 'Anna')), 1, 5)).toEqual([
			'Anna',
			null,
			1,
			10,
			'Rome',
		]);
		const book = await merge(people, insertRow, width(1));
		expect(sheetOf(book!).columns[0]).toMatchObject({ min: 1, max: 1, width: 30 });
	});
	it('keeps rows appended to a sorted table', async () => {
		const book = await merge(people, sortRows, table([], [], [], [], [], ['Fay', 6]));
		expect(values(book, 0, 2)).toEqual(['Eve', 5]);
		expect(values(book, 5, 2)).toEqual(['Fay', 6]);
	});
	it('keeps an appended row and an edit of an earlier one', async () => {
		const book = await merge(
			people,
			table([], [], [], [], [], ['Fay', 5]),
			all(type(4, 1, 50), type(4, 2, 'for Eve'), height(4)),
		);
		expect(values(book, 4)).toEqual(['Eve', 50, 'for Eve', null]);
		expect(values(book, 5, 2)).toEqual(['Fay', 5]);
	});
	it('keeps separate edits of one row, also when a value was used elsewhere', async () => {
		const states = table(['Ann', 'Open'], ['Bob', 'Done'], ['Cid', 'Open']);
		const book = await merge(
			states,
			all(type(0, 1, 'Done'), type(1, 1, 'Open')),
			all(type(0, 2, 'for Ann'), type(1, 2, 'for Bob')),
		);
		expect(values(book, 0)).toEqual(['Ann', 'Done', 'for Ann', null]);
		expect(values(book, 1)).toEqual(['Bob', 'Open', 'for Bob', null]);
	});
	it('keeps an edit beside a renamed item and one in a column of updated numbers', async () => {
		expect(values(await merge(people, type(4, 0, 'Eva'), type(4, 2, 'x')), 4)).toEqual([
			'Eva',
			5,
			'x',
			null,
		]);
		const prices = all(type(0, 1, 11), type(1, 1, 12), type(2, 1, 13), type(3, 1, 14));
		expect(values(await merge(people, prices, type(4, 1, 15)), 4, 2)).toEqual(['Eve', 15]);
	});
	it('merges when both versions moved the rows alike', async () => {
		const book = await merge(people, insertRow, all(insertRow, type(0, 2, 'for Ann')));
		expect(values(book, 0)).toEqual(['Ann', 1, 'for Ann', null]);
		expect(values(book, 5, 2)).toEqual(['Eve', 5]);
	});
});

describe('random moves and edits', () => {
	/** A small repeatable generator (mulberry32). */
	const random = (seed: number) => () => {
		seed = (seed + 0x6d2b79f5) | 0;
		let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
		t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
		return ((t ^ (t >>> 14)) >>> 0) / 4_294_967_296;
	};
	it('never puts an edit beside another item, and merges those that no move reaches', async () => {
		let merged = 0;
		for (let seed = 1; seed <= 60; seed++) {
			const next = random(seed);
			const pick = (count: number) => Math.floor(next() * count);
			const names = ['Ann', 'Bob', 'Cid', 'Dee', 'Eve', 'Fay', 'Gus', 'Hal'];
			const rows = names.map((name) => [name, pick(3), ['Open', 'Done'][pick(2)]!]);
			const kind = pick(3);
			const at = pick(names.length);
			const move = session((own) => {
				if (kind === 0) own.insertRows(0, at, 1 + pick(2));
				else if (kind === 1) own.deleteRows(0, at, 1);
				else
					own.sort(
						0,
						{ start: { row: at, col: 0 }, end: { row: names.length - 1, col: 2 } },
						[{ col: pick(3), descending: true }],
						false,
					);
				if (kind === 0 && pick(2))
					table(...Array.from({ length: at }, () => []), ['New', 1])(own.workbook);
			});
			const row = pick(names.length);
			const book = await merge(table(...rows), move, type(row, 3, `for ${names[row]}`));
			if (row < at) expect(book, `seed ${seed}`).toBeDefined();
			if (!book) continue;
			merged++;
			const found = [...sheetOf(book).rows.values()].filter((cells) => cells.get(3)?.value);
			expect(
				found.map((cells) => cells.get(0)?.value),
				`seed ${seed}`,
			).toEqual([names[row]]);
		}
		expect(merged).toBeGreaterThan(10);
	});
});
