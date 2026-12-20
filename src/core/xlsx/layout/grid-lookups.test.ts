import { describe, expect, it } from 'vitest';
import type { CellRange } from '../address';
import { putCell } from '../cells';
import { createEditSession } from '../edit/session';
import { cellView, effectiveStyleId } from './cell-view';
import { SheetOverlayIndex } from './sheet-overlay-index';
import type { Workbook, Worksheet } from '../model';
import { createWorkbook } from '../workbook';

// `SheetOverlayIndex` (passed as `CellViewOptions.overlay` by `CellViewCache`) answers the per-cell
// lookups of `cellView` (comments, hyperlinks, drop-down validations, merges and column styles)
// from an index instead of scanning the sheet's lists for every cell. It is held to the list
// scans: the views it gives equal them on busy sheets, through edits and structural changes, a
// stale index is caught, and a screen of cells no longer scans the lists.

const rng = (seed: number) => () => ((seed = (seed * 16807) % 2147483647) - 1) / 2147483646;
const range = (r0: number, c0: number, r1: number, c1: number): CellRange => ({
	start: { row: r0, col: c0 },
	end: { row: r1, col: c1 },
});

const ROWS = 320;
const COLS = 24;

/** A sheet with overlapping, tall, inverted and repeated comments, links, validations and merges. */
function busySheet(
	seed: number,
	scale = 1,
): { workbook: Workbook; sheet: Worksheet; rand: () => number } {
	const rand = rng(seed);
	const int = (n: number) => Math.floor(rand() * n);
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	const someRange = (): CellRange => {
		const k = rand();
		const r = int(ROWS);
		const c = int(COLS);
		if (k < 0.05) return range(int(10), c, 5000 + int(20_000), c + int(3)); // spans many row blocks
		if (k < 0.08) return range(r + 3, c, r, c + 1); // inverted
		return range(r, c, r + int(4), c + int(3));
	};
	for (let row = 0; row < ROWS; row++)
		for (let col = 0; col < COLS; col++) {
			const k = rand();
			if (k < 0.3)
				putCell(sheet, row, col, {
					value: k < 0.1 ? 'some longer text that overflows' : Math.round(k * 1000),
				});
			else if (k < 0.33) putCell(sheet, row, col, { value: null, styleId: 0 });
		}
	for (let i = 0; i < 300 * scale; i++)
		sheet.comments.push({
			address: { row: int(ROWS), col: int(COLS) },
			author: 'a',
			text: `c${i}`,
		});
	for (let i = 0; i < 200 * scale; i++) {
		const link = {
			range: someRange(),
			target: `https://example.test/${i}`,
		} as Worksheet['hyperlinks'][number];
		if (i % 3 === 0) link.tooltip = `tip ${i}`;
		if (i % 5 === 0) delete link.target;
		if (i % 5 === 0) link.location = `Sheet1!A${i + 1}`;
		sheet.hyperlinks.push(link);
	}
	for (let i = 0; i < 120 * scale; i++) {
		const dv: Worksheet['dataValidations'][number] = {
			ranges: [someRange(), ...(rand() < 0.3 ? [someRange()] : [])],
			type: rand() < 0.7 ? 'list' : 'whole',
			formula1: '"a,b"',
		};
		const k = rand();
		if (k < 0.3) dv.showDropDown = false;
		else if (k < 0.6) dv.showDropDown = true;
		sheet.dataValidations.push(dv);
	}
	for (let i = 0; i < 250 * scale; i++) sheet.merges.push(someRange());
	for (let i = 0; i < 30; i++) {
		const min = int(COLS);
		sheet.columns.push({ min, max: min + int(5), styleId: int(3) });
	}
	for (let i = 0; i < 40; i++) sheet.rowInfo.set(int(ROWS), { styleId: int(3) });
	return { workbook, sheet, rand };
}

const cellViewOf = (workbook: Workbook, row: number, col: number, overlay?: SheetOverlayIndex) =>
	cellView(workbook, 0, row, col, undefined, overlay ? { overlay } : {});

function expectSameViews(workbook: Workbook, overlay: SheetOverlayIndex, label: string): void {
	for (let row = 0; row < ROWS + 4; row++)
		for (let col = 0; col < COLS + 2; col++)
			expect(cellViewOf(workbook, row, col, overlay), `${label} ${row}:${col}`).toEqual(
				cellViewOf(workbook, row, col),
			);
}

describe('sheet overlay index', () => {
	it('cell views equal the list scans on busy sheets', () => {
		for (const seed of [1, 2, 3, 4]) {
			const { workbook, sheet } = busySheet(seed);
			const overlay = new SheetOverlayIndex(sheet);
			expectSameViews(workbook, overlay, `seed ${seed}`);
			for (let col = 0; col < COLS + 6; col++)
				expect(overlay.columnStyleId(col), `seed ${seed} column ${col}`).toBe(
					effectiveStyleId(sheet, ROWS + 50, col),
				);
		}
	});

	it('stay equal across edits and structural changes when rebuilt after each, as the grid does', () => {
		for (const seed of [5, 6, 7]) {
			const { workbook, rand } = busySheet(seed);
			const int = (n: number) => Math.floor(rand() * n);
			const session = createEditSession(workbook, { historyLimit: 30, autoRowHeight: false });
			for (let step = 0; step < 25; step++) {
				const k = rand();
				const at = { row: int(ROWS), col: int(COLS) };
				try {
					if (k < 0.15) session.setComment(0, at, rand() < 0.7 ? 'note' : undefined, 'me');
					else if (k < 0.3)
						session.setHyperlink(
							0,
							range(at.row, at.col, at.row + 2, at.col + 1),
							rand() < 0.7 ? { target: 'https://x.test' } : undefined,
						);
					else if (k < 0.4)
						session.setDataValidation(
							0,
							rand() < 0.7 ? { ranges: [], type: 'list', formula1: '"x,y"' } : undefined,
							range(at.row, at.col, at.row + 3, at.col),
						);
					else if (k < 0.5)
						session.merge(0, range(at.row, at.col, at.row + 1, at.col + 1), 'merge');
					else if (k < 0.55) session.unmerge(0, range(at.row, at.col, at.row + 5, at.col + 5));
					else if (k < 0.65) session.insertRows(0, at.row, 1 + int(3));
					else if (k < 0.72) session.deleteRows(0, at.row, 1 + int(2));
					else if (k < 0.8) session.insertColumns(0, at.col, 1);
					else if (k < 0.85) session.deleteColumns(0, at.col, 1);
					else if (k < 0.92) session.undo();
					else session.setCellInput(0, at.row, at.col, 'edited text value');
				} catch {
					// Refused edits (a merge over a merge, a split array) leave the sheet as it was.
				}
				// The grid builds a fresh index after each change (`CellViewCache.clear`).
				const sheet = workbook.sheets[0]!;
				expectSameViews(workbook, new SheetOverlayIndex(sheet), `seed ${seed} step ${step}`);
			}
		}
	}, 120_000);

	it('negative control: an index kept across an edit answers for the old sheet', () => {
		const { workbook, sheet } = busySheet(9);
		const stale = new SheetOverlayIndex(sheet);
		stale.hasComment(0, 0);
		stale.isMerged(0, 0);
		const session = createEditSession(workbook, { historyLimit: 5, autoRowHeight: false });
		const free = { row: ROWS + 2, col: 1 };
		session.setComment(0, free, 'new note', 'me');
		expect(cellViewOf(workbook, free.row, free.col).hasComment).toBe(true);
		expect(cellViewOf(workbook, free.row, free.col, stale).hasComment).toBe(false);
	});

	it('a cell view no longer scans the sheet lists: list reads per painted screen (cost)', () => {
		const { workbook, sheet } = busySheet(11, 40); // 12k comments, 8k links, 4.8k validations, 10k merges
		let reads = 0;
		const counted = <T extends object>(list: T[]): T[] =>
			new Proxy(list, {
				get(target, key, receiver) {
					if (typeof key === 'string' && /^\d+$/.test(key)) reads++;
					return Reflect.get(target, key, receiver);
				},
			});
		sheet.comments = counted(sheet.comments);
		sheet.hyperlinks = counted(sheet.hyperlinks);
		sheet.dataValidations = counted(sheet.dataValidations);
		sheet.merges = counted(sheet.merges);
		const listed =
			sheet.comments.length +
			sheet.hyperlinks.length +
			sheet.dataValidations.length +
			sheet.merges.length;
		const screen = (overlay?: SheetOverlayIndex) => {
			for (let row = 100; row < 150; row++)
				for (let col = 0; col < 20; col++) cellViewOf(workbook, row, col, overlay);
		};
		reads = 0;
		screen();
		const scanned = reads;
		reads = 0;
		screen(new SheetOverlayIndex(sheet));
		const indexed = reads;
		// Negative control: unindexed, the 1,000 cells read about half the comment list each, or more.
		expect(scanned).toBeGreaterThan(1000 * (sheet.comments.length / 2));
		// Indexed: building the index reads each list once; then each cell reads the ranges filed in
		// its row block and the tall ones (about 5% of this sheet's ranges span thousands of rows).
		expect(indexed).toBeLessThan(listed * 3);
		expect(indexed * 50).toBeLessThan(scanned);
	});
});
