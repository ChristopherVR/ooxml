import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import type { EditSession } from '../edit/types';
import type { InkObject, SlicerFrameObject, Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { STAMPS, type Stamp, sharedWorkbook, stampOf, LIST_PARTS } from './schema';
import { SETTING_KEYS } from './settings';
import { type Peer, peer, sync } from './test-support/peers';

const range = (ref: string) => parseRange(ref)!;

/** Two sheets with a table and a report, as every person of these rooms opened it. */
async function file(change?: (edit: EditSession) => void): Promise<Workbook> {
	const workbook = createWorkbook({ sheets: ['Data', 'Summary'] });
	const edit = createEditSession(workbook, { autoRowHeight: false });
	[
		['Category', 'Amount'],
		['Fruit', '10'],
		['Veg', '5'],
	].forEach((row, r) => row.forEach((value, c) => edit.setCellInput(0, r, c, value)));
	edit.createPivotTable(
		1,
		{ row: 0, col: 0 },
		{ source: 'Data!A1:B3', rowField: 'Category', valueField: 'Amount' },
	);
	edit.createTable(0, range('A1:B3'), true);
	change?.(edit);
	return loadXlsx(await saveXlsx(workbook));
}

/** A room of `workbook` as a build that did not know `stamps` left it. */
function olderRoom(workbook: Workbook, stamps: readonly Stamp[]): Peer {
	const { doc } = peer(workbook, undefined, 9);
	const shared = sharedWorkbook(doc);
	doc.transact(() => {
		for (const stamp of stamps) shared.meta.delete(stamp);
		for (const part of LIST_PARTS) if (stamps.includes(stampOf(part))) shared.parts[part].clear();
		if (!stamps.includes('settings')) return;
		shared.book.clear();
		for (const [, map] of shared.sheets) {
			const props = (map as Y.Map<unknown>).get('props') as Y.Map<unknown>;
			for (const key of SETTING_KEYS) props.delete(key);
		}
	});
	return { doc } as Peer;
}

const insertSlicer = (edit: EditSession, column = 'Category') =>
	edit.insertSlicer(0, {
		kind: 'table',
		table: edit.workbook.sheets[0]!.tables[0]!.name,
		column,
	});
const slicers = ({ edit: { workbook } }: Peer) =>
	(workbook.slicers?.slicers ?? []).map(({ name }) => name).sort();
const drawn = ({ edit: { workbook } }: Peer, kind: string) =>
	workbook.sheets.flatMap((sheet) => sheet.drawings.filter((d) => d.kind === kind)).length;
/** Someone without anything of their own types a value. */
const type = (p: Peer): void => p.edit.setCellInput(0, 8, 0, 'typed');

describe('a room of an older build', () => {
	it('keeps and publishes the slicers of each peer when a colleague without any edits', async () => {
		const old = olderRoom(await file(), ['slicers']);
		const a = peer(await file((edit) => insertSlicer(edit)), old, 1);
		const b = peer(await file((edit) => insertSlicer(edit, 'Amount')), old, 2);
		const c = peer(await file(), old, 3);
		type(c);
		sync(a, b, c);
		sync(a, b, c);
		for (const p of [a, b, c]) {
			expect(slicers(p)).toEqual(['Amount', 'Category']);
			expect(drawn(p, 'slicer')).toBe(2);
			expect(p.errors).toEqual([]);
		}
		expect(a.room.canUndo()).toBe(false);
	});

	it('adds the slicer of a file that two people opened once', async () => {
		const old = olderRoom(await file(), ['slicers']);
		const bytes = await saveXlsx(await file((edit) => insertSlicer(edit)));
		const a = peer(await loadXlsx(bytes), old, 1);
		const b = peer(await loadXlsx(bytes), old, 2);
		const c = peer(await file(), old, 3);
		type(c);
		sync(a, b, c);
		sync(a, b, c);
		for (const p of [a, b, c]) expect(slicers(p)).toEqual(['Category']);
	});

	it('names a slicer apart from one of the room on another column', async () => {
		const named = (column: string) =>
			file((edit) => {
				const name = insertSlicer(edit, column);
				const { slicers: book, sheets, definedNames } = edit.workbook;
				const frame = sheets[0]!.drawings.find((d): d is SlicerFrameObject => d.kind === 'slicer')!;
				const cache = book!.caches[0]!;
				definedNames.find((entry) => entry.name === cache.name)!.name = 'Slicer_Mine';
				cache.name = 'Slicer_Mine';
				Object.assign(book!.slicers[0]!, { name: 'Mine', cache: 'Slicer_Mine' });
				Object.assign(frame, {
					name: 'Mine',
					sourceXml: frame.sourceXml!.replaceAll(`name="${name}"`, 'name="Mine"'),
				});
			});
		const old = olderRoom(await file(), ['slicers']);
		const a = peer(await named('Category'), old, 1);
		const b = peer(await named('Amount'), old, 2);
		type(b);
		sync(a, b);
		sync(a, b);
		expect(slicers(a)).toHaveLength(2);
		expect(slicers(b)).toEqual(slicers(a));
		expect(new Set(a.edit.workbook.slicers!.caches.map(({ sourceName }) => sourceName))).toEqual(
			new Set(['Category', 'Amount']),
		);
	});

	it('holds the slicers of a peer that may not write yet', async () => {
		const old = olderRoom(await file(), ['slicers']);
		const a = peer(await file((edit) => insertSlicer(edit)), old, 1);
		const c = peer(await file(), old, 3);
		a.gate(false);
		type(c);
		sync(a, c);
		c.edit.renameSheet(1, 'Report');
		sync(a, c);
		expect(slicers(a)).toEqual(['Category']);
		expect(slicers(c)).toEqual([]);
		a.gate(true);
		sync(a, c);
		expect(slicers(c)).toEqual(['Category']);
		c.edit.deleteSlicer('Category');
		sync(a, c);
		expect(slicers(a)).toEqual([]);
	});

	it('sends the lists of every sheet with the edit of one cell that begins to share them', async () => {
		const old = olderRoom(await file(), STAMPS);
		const mine = await file((edit) => {
			insertSlicer(edit);
			edit.setComment(1, { row: 20, col: 0 }, 'on the other sheet', 'Ann');
		});
		const a = peer(mine, old, 1);
		type(a);
		const c = peer(createWorkbook(), a, 3);
		expect(slicers(c)).toEqual(['Category']);
		expect(c.edit.workbook.sheets[1]!.comments.map(({ text }) => text)).toContain(
			'on the other sheet',
		);
		expect(c.edit.workbook.sheets[1]!.pivotTables).toHaveLength(1);
		expect([...a.errors, ...c.errors]).toEqual([]);
	});

	it.each<[string, Stamp, (edit: EditSession) => void, (workbook: Workbook) => unknown]>([
		[
			'comments',
			'parts',
			(edit) => edit.setComment(1, { row: 9, col: 5 }, 'mine', 'Ann'),
			(workbook) => workbook.sheets[1]!.comments.map(({ text }) => text),
		],
		[
			'links',
			'parts',
			(edit) => edit.setHyperlink(1, range('F1:F1'), { target: 'https://example.com/' }),
			(workbook) => workbook.sheets[1]!.hyperlinks.map(({ target }) => target),
		],
		[
			'reports',
			'pivots',
			(edit) =>
				edit.createPivotTable(
					1,
					{ row: 0, col: 8 },
					{ source: 'Data!A1:B3', rowField: 'Category', valueField: 'Amount' },
				),
			(workbook) => workbook.sheets[1]!.pivotTables?.map(({ name }) => name),
		],
		[
			'frozen panes',
			'settings',
			(edit) => edit.setFreeze(1, { rows: 2, cols: 0 }),
			(workbook) => workbook.sheets[1]!.view.freeze,
		],
		[
			'structure protection',
			'settings',
			(edit) => edit.setWorkbookProtection(true),
			(workbook) => workbook.structureLocked,
		],
	])('keeps and publishes %s', async (_name, stamp, change, read) => {
		const old = olderRoom(await file(), [stamp]);
		const mine = await file(change);
		const expected = structuredClone(read(mine));
		const a = peer(mine, old, 1);
		const c = peer(await file(), old, 3);
		type(c);
		sync(a, c);
		sync(a, c);
		expect(expected).toBeTruthy();
		for (const p of [a, c]) {
			expect(read(p.edit.workbook)).toEqual(expected);
			expect(p.errors).toEqual([]);
		}
	});

	it('keeps ink the room cannot carry when a colleague draws', async () => {
		const ink = (name: string, truncated = false): InkObject => ({
			kind: 'ink',
			name,
			anchor: {
				from: { row: 1, col: 5, rowOffset: 0, colOffset: 0 },
				ext: { cx: 9525, cy: 9525 },
			},
			strokes: [{ path: 'M0 0L4 4', color: '#112233', width: 1, opacity: 1 }],
			width: 4,
			height: 4,
			...(truncated && { truncated: true as const }),
		});
		const a = peer(await file(), undefined, 1);
		const mine = await file();
		mine.sheets[0]!.drawings.push(ink('Cut short', true));
		const b = peer(mine, a, 2);
		a.edit.addInk(0, ink('New').anchor, { strokes: ink('New').strokes, width: 4, height: 4 });
		sync(a, b);
		expect(drawn(b, 'ink')).toBe(2);
		expect(drawn(a, 'ink')).toBe(1);
	});
});
