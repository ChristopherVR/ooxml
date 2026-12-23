import { describe, expect, it } from 'vitest';
import type { SnapshotMergeResult } from '../../opc/merge-snapshots';
import type { MergeSide } from '../../text/merge-overlap';
import { deleteCell, getCell, putCell } from '../cells';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/load';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/save';
import { mergeWorkbookSnapshots } from './merge-snapshots';

type Files = readonly [Uint8Array, Uint8Array, Uint8Array];
const sheetOf = (book: Workbook) => book.sheets[0]!;

/** Three saved files from one workbook and an edit of each version. */
async function files(
	start: (book: Workbook) => void,
	mine: (book: Workbook) => void,
	theirs: (book: Workbook) => void,
): Promise<Files> {
	const book = createWorkbook();
	start(book);
	const base = await saveXlsx(book);
	const edited = async (edit: (book: Workbook) => void) => {
		const copy = await loadXlsx(base);
		edit(copy);
		return saveXlsx(copy);
	};
	return [base, await edited(mine), await edited(theirs)];
}
function overlapsOf(result: SnapshotMergeResult) {
	if (result.status !== 'unresolved') throw new Error('Expected overlaps');
	expect(result.overlaps, result.issues.join('\n')).toBeDefined();
	return result.overlaps!;
}
async function choose(versions: Files, ...sides: MergeSide[]) {
	const overlaps = overlapsOf(await mergeWorkbookSnapshots(...versions));
	expect(overlaps).toHaveLength(sides.length);
	const result = await mergeWorkbookSnapshots(...versions, {
		choices: Object.fromEntries(overlaps.map(({ id }, at) => [id, sides[at]!])),
	});
	if (result.status !== 'merged') throw new Error(result.issues.join('\n'));
	return loadXlsx(result.bytes);
}
const type = (book: Workbook, row: number, col: number, value: string | number, formula?: string) =>
	putCell(sheetOf(book), row, col, { value, ...(formula ? { formula } : {}) });

describe('choosing a version for each overlap of a workbook', () => {
	it('names cells by sheet and address and applies each choice with the other changes', async () => {
		const versions = await files(
			(book) => {
				sheetOf(book).name = 'My Sheet';
				type(book, 0, 0, 'base');
				type(book, 3, 1, 1);
			},
			(book) => {
				type(book, 0, 0, 'mine');
				type(book, 3, 1, 4, '2+2');
				type(book, 5, 0, 'only mine');
			},
			(book) => {
				type(book, 0, 0, 'theirs');
				type(book, 3, 1, 3);
				type(book, 6, 0, 'only theirs');
			},
		);
		expect(overlapsOf(await mergeWorkbookSnapshots(...versions))).toMatchObject([
			{
				kind: 'edited',
				where: "'My Sheet'!A1",
				base: { text: 'base' },
				mine: { text: 'mine' },
				theirs: { text: 'theirs' },
			},
			{ where: "'My Sheet'!B4", mine: { text: '=2+2' }, theirs: { text: '3' } },
		]);
		const book = await choose(versions, 'theirs', 'mine');
		expect(getCell(sheetOf(book), 0, 0)?.value).toBe('theirs');
		expect(getCell(sheetOf(book), 3, 1)?.formula).toBe('2+2');
		expect(getCell(sheetOf(book), 5, 0)?.value).toBe('only mine');
		expect(getCell(sheetOf(book), 6, 0)?.value).toBe('only theirs');
	});

	it.each(['mine', 'theirs'] as const)('settles a cleared and a changed cell: %s', async (side) => {
		const versions = await files(
			(book) => type(book, 0, 0, 'base'),
			(book) => deleteCell(sheetOf(book), 0, 0),
			(book) => type(book, 0, 0, 'theirs'),
		);
		expect(overlapsOf(await mergeWorkbookSnapshots(...versions))[0]).toMatchObject({
			kind: 'removed',
			mine: null,
		});
		const cell = getCell(sheetOf(await choose(versions, side)), 0, 0);
		expect(cell?.value).toBe(side === 'mine' ? undefined : 'theirs');
	});

	it('takes the value and the format of a cell together, and shows both', async () => {
		const format = (book: Workbook, bold: boolean) => {
			const style = structuredClone(book.styles[0]!);
			style.font[bold ? 'bold' : 'italic'] = true;
			book.styles.push(style);
			getCell(sheetOf(book), 0, 0)!.styleId = book.styles.length - 1;
		};
		const versions = await files(
			(book) => type(book, 0, 0, 'base'),
			(book) => {
				type(book, 0, 0, 'mine');
				format(book, true);
			},
			(book) => format(book, false),
		);
		const [overlap] = overlapsOf(await mergeWorkbookSnapshots(...versions));
		expect(overlap!.mine).toEqual({ text: 'mine', details: ['font/bold: true'] });
		expect(overlap!.theirs).toEqual({ text: 'base', details: ['font/italic: true'] });
		const book = await choose(versions, 'theirs');
		const cell = getCell(sheetOf(book), 0, 0)!;
		expect(cell.value).toBe('base');
		expect(book.styles[cell.styleId!]!.font).toMatchObject({ italic: true });
		expect(book.styles[cell.styleId!]!.font.bold).toBeFalsy();
	});

	it('names a note once although the workbook holds it in two forms', async () => {
		const note = (book: Workbook, text: string) => {
			sheetOf(book).comments = [{ address: { row: 1, col: 1 }, author: 'A', text }];
		};
		const versions = await files(
			(book) => note(book, 'old'),
			(book) => note(book, 'mine'),
			(book) => note(book, 'theirs'),
		);
		expect(overlapsOf(await mergeWorkbookSnapshots(...versions))).toMatchObject([
			{ where: 'Note Sheet1!B2', mine: { text: 'mine' }, theirs: { text: 'theirs' } },
		]);
		expect(sheetOf(await choose(versions, 'mine')).comments[0]!.text).toBe('mine');
		expect(sheetOf(await choose(versions, 'theirs')).comments[0]!.text).toBe('theirs');
	});

	it('settles the height of a row', async () => {
		const height = (value: number) => (book: Workbook) => {
			sheetOf(book).rowInfo.set(2, { height: value, customHeight: true });
		};
		const versions = await files(height(20), height(30), height(40));
		expect(overlapsOf(await mergeWorkbookSnapshots(...versions))).toMatchObject([
			{ where: 'Sheet1, row 3', mine: { details: ['size: 30'] } },
		]);
		expect(sheetOf(await choose(versions, 'theirs')).rowInfo.get(2)?.height).toBe(40);
	});

	it.each([
		[
			'a renamed sheet',
			(book: Workbook, text: string) => {
				sheetOf(book).name = text;
			},
		],
		[
			'an array formula',
			(book: Workbook, text: string) =>
				putCell(sheetOf(book), 0, 0, {
					value: 1,
					formula: `SUM(A2:A${text.length})`,
					arrayRange: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
				}),
		],
		[
			'a cell another version merged away',
			(book: Workbook, text: string) => {
				type(book, 0, 1, text);
				if (text === 'mine')
					sheetOf(book).merges.push({ start: { row: 0, col: 0 }, end: { row: 0, col: 1 } });
			},
		],
	])('offers whole files only when %s is among the overlaps', async (_what, edit) => {
		const versions = await files(
			(book) => type(book, 4, 4, 'base'),
			(book) => {
				type(book, 4, 4, 'mine');
				edit(book, 'mine');
			},
			(book) => {
				type(book, 4, 4, 'theirs');
				edit(book, 'theirs');
			},
		);
		const result = await mergeWorkbookSnapshots(...versions);
		expect(result.status).toBe('unresolved');
		expect(result).not.toHaveProperty('overlaps');
	});

	const column =
		(...values: string[]) =>
		(book: Workbook) => {
			for (let row = 0; row < 8; row++) deleteCell(sheetOf(book), row, 0);
			values.forEach((value, row) => value && type(book, row, 0, value));
		};
	it.each([
		['inserted a row', column('v0', 'new', 'v1', 'v2', 'v3', 'v4')],
		['inserted an empty row', column('v0', '', 'v1', 'v2', 'v3', 'v4')],
		['deleted a row', column('v0', 'v2', 'v3', 'v4')],
		['deleted this row', column('v0', 'v1', 'v2', 'v4')],
		['sorted the rows', column('v4', 'v3', 'v1', 'v2', 'v0')],
	])('does not offer a cell that is another one since a version %s', async (_what, moved) => {
		const start = column('v0', 'v1', 'v2', 'v3', 'v4');
		const edit = (book: Workbook) => type(book, 3, 0, 'v3 edited');
		for (const versions of [await files(start, moved, edit), await files(start, edit, moved)]) {
			const result = await mergeWorkbookSnapshots(...versions);
			expect(result.status).toBe('unresolved');
			expect(result).not.toHaveProperty('overlaps');
		}
	});

	it('does not offer a note that a version moved to another cell', async () => {
		const note = (row: number, text: string) => (book: Workbook) => {
			sheetOf(book).comments = [{ address: { row, col: 1 }, author: 'A', text }];
		};
		const versions = await files(note(1, 'old'), note(2, 'old'), note(1, 'edited'));
		const result = await mergeWorkbookSnapshots(...versions);
		expect(result.status).toBe('unresolved');
		expect(result).not.toHaveProperty('overlaps');
	});

	it('still offers cells that take a value other cells have too', async () => {
		const versions = await files(
			column('Open', 'Done', 'Open', 'Done'),
			column('Done', 'Done', 'Open', 'Done'),
			column('Blocked', 'Done', 'Open', 'Done'),
		);
		expect(getCell(sheetOf(await choose(versions, 'mine')), 0, 0)?.value).toBe('Done');
	});

	it('offers whole files only for more overlaps than anyone would go through', async () => {
		const fill = (name: string) => (book: Workbook) => {
			for (let row = 0; row < 501; row++) type(book, row, 0, `${name}${row}`);
		};
		const result = await mergeWorkbookSnapshots(
			...(await files(fill('base'), fill('mine'), fill('theirs'))),
		);
		expect(result.status).toBe('unresolved');
		expect(result).not.toHaveProperty('overlaps');
	});
});
