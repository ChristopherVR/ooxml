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

/** A room of `workbook`, after `change`, as a build that did not know `stamps` left it. */
function olderRoom(
	workbook: Workbook,
	stamps: readonly Stamp[],
	change?: (edit: EditSession) => void,
): Peer {
	const { doc, edit, room } = peer(workbook, undefined, 9);
	change?.(edit);
	// Someone of this build would bring the stamps back.
	room.dispose();
	const shared = sharedWorkbook(doc);
	doc.transact(() => {
		for (const stamp of stamps) shared.meta.delete(stamp);
		for (const part of LIST_PARTS) if (stamps.includes(stampOf(part))) shared.parts[part].clear();
		if (stamps.includes('look')) shared.look.clear();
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
const stamps = ({ doc }: Peer) =>
	STAMPS.filter((stamp) => sharedWorkbook(doc).meta.get(stamp) === 1);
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

	describe.each([
		[1, 2],
		[2, 1],
	])('opened first by someone with an empty workbook (%i, %i)', (first, second) => {
		it('takes the slicers of whoever has some later', async () => {
			const old = olderRoom(await file(), ['slicers']);
			const a = peer(createWorkbook(), old, first);
			expect(stamps(a)).not.toContain('slicers');
			const b = peer(await file((edit) => insertSlicer(edit)), old, second);
			sync(a, b);
			type(a);
			sync(a, b);
			for (const p of [a, b]) {
				expect(slicers(p)).toEqual(['Category']);
				expect(p.errors).toEqual([]);
			}
			expect((await loadXlsx(await saveXlsx(b.edit.workbook))).slicers!.slicers).toHaveLength(1);
		});

		it('takes everything they have when it says nothing at all', async () => {
			const old = olderRoom(await file(), STAMPS);
			// A new file that was saved once has properties, which are nobody's.
			const a = peer(await loadXlsx(await saveXlsx(createWorkbook())), old, first);
			type(a);
			expect(stamps(a)).toEqual([]);
			const mine = await file((edit) => {
				insertSlicer(edit);
				edit.setComment(1, { row: 20, col: 0 }, 'mine', 'Ann');
				edit.setFreeze(1, { rows: 2, cols: 0 });
			});
			const b = peer(mine, old, second);
			sync(a, b);
			sync(a, b);
			for (const p of [a, b, peer(createWorkbook(), a, 7)]) {
				const summary = p.edit.workbook.sheets[1]!;
				expect(slicers(p)).toEqual(['Category']);
				expect(summary.comments.map(({ text }) => text)).toEqual(['mine']);
				expect(summary.view.freeze).toEqual({ rows: 2, cols: 0 });
				expect(summary.pivotTables).toHaveLength(1);
				expect(p.edit.workbook.sheets[0]!.tables).toHaveLength(1);
				expect(p.errors).toEqual([]);
			}
		});

		it('shares the first item of a kind, which its author can take back', async () => {
			const old = olderRoom(await file(), ['slicers', 'settings']);
			const a = peer(createWorkbook(), old, first);
			insertSlicer(a.edit);
			expect(stamps(a)).toContain('slicers');
			expect(stamps(a)).not.toContain('settings');
			a.edit.setFreeze(1, { rows: 1, cols: 0 });
			const b = peer(createWorkbook(), a, second);
			const freeze = (p: Peer) => p.edit.workbook.sheets[1]!.view.freeze;
			expect([slicers(b), freeze(b)]).toEqual([['Category'], { rows: 1, cols: 0 }]);
			a.room.undo();
			a.room.undo();
			sync(a, b);
			for (const p of [a, b]) {
				expect(slicers(p)).toEqual([]);
				expect(freeze(p)).toBeUndefined();
				// What everybody shares by now is not taken back with it.
				expect(stamps(p)).toEqual([...STAMPS]);
			}
			a.room.redo();
			sync(a, b);
			for (const p of [a, b]) expect(slicers(p)).toEqual(['Category']);
		});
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
		const a = peer(await file((edit) => insertSlicer(edit)), old, 1, false);
		const c = peer(await file(), old, 3);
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

	it('sends the lists of every sheet when someone who may write joins', async () => {
		const old = olderRoom(await file(), STAMPS);
		const mine = await file((edit) => {
			insertSlicer(edit);
			edit.setComment(1, { row: 20, col: 0 }, 'on the other sheet', 'Ann');
		});
		const a = peer(mine, old, 1);
		expect(a.room.canUndo()).toBe(false);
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
			'shapes',
			'shapes',
			(edit) =>
				edit.addShape(
					1,
					{
						from: { row: 20, col: 1, rowOffset: 0, colOffset: 0 },
						ext: { cx: 900000, cy: 500000 },
					},
					{ kind: 'textBox', text: 'mine', name: 'Box' },
				),
			(workbook) =>
				workbook.sheets[1]!.drawings.map((d) => d.kind === 'unsupported' && d.shape?.text?.text),
		],
		[
			'form controls',
			'controls',
			(edit) =>
				edit.workbook.sheets[1]!.drawings.push({
					kind: 'formControl',
					controlType: 'checkbox',
					name: 'Box 1',
					caption: 'Mine',
					linkedCell: '$A$1',
					checked: 'checked',
					shapeId: 1025,
					sourceXml: '',
					vmlOnly: true,
					anchor: {
						from: { row: 20, col: 1, rowOffset: 0, colOffset: 0 },
						to: { row: 22, col: 3, rowOffset: 0, colOffset: 0 },
					},
				}),
			(workbook) =>
				workbook.sheets[1]!.drawings.map((d) => d.kind === 'formControl' && [d.name, d.caption]),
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

	it.each([
		[1, 2],
		[2, 1],
	])('is one of this build for good, whatever clients %i and %i undo', async (first, second) => {
		const old = olderRoom(await file(), STAMPS);
		const own = (name: string) =>
			file((edit) => {
				insertSlicer(edit, name === 'Ann' ? 'Category' : 'Amount');
				edit.setComment(1, { row: name === 'Ann' ? 20 : 21, col: 0 }, `of ${name}`, name);
				edit.setHyperlink(1, range(name === 'Ann' ? 'F1:F1' : 'G1:G1'), {
					target: `https://example.com/${name}`,
				});
				edit.setFreeze(1, { rows: 2, cols: 0 });
			});
		// Neither hears of the other before both have opened the room and typed something.
		const a = peer(await own('Ann'), old, first);
		const b = peer(await own('Bob'), old, second);
		type(a);
		b.edit.setCellInput(0, 9, 0, 'too');
		sync(a, b);
		for (const p of [a, b]) {
			expect(p.room.undo()).toBe(true);
			expect(p.room.canUndo()).toBe(false);
			sync(a, b);
		}
		const c = peer(createWorkbook(), b, 3);
		for (const p of [a, b, c]) {
			const summary = p.edit.workbook.sheets[1]!;
			expect(summary.comments.map(({ text }) => text)).toEqual(['of Ann', 'of Bob']);
			expect(summary.hyperlinks.map(({ target }) => target).sort()).toEqual([
				'https://example.com/Ann',
				'https://example.com/Bob',
			]);
			expect(summary.view.freeze).toEqual({ rows: 2, cols: 0 });
			expect(slicers(p)).toEqual(['Amount', 'Category']);
			expect(stamps(p)).toEqual(['parts', 'pivots', 'settings', 'slicers']);
			expect(p.edit.workbook.sheets[0]!.rows.get(8)?.get(0)).toBeUndefined();
			expect(p.errors).toEqual([]);
		}
	});

	it('shares the look of the workbook from the first change of it on', async () => {
		const old = olderRoom(await file(), ['look']);
		const a = peer(await file(), old, 1);
		const b = peer(await file(), old, 2);
		type(a);
		sync(a, b);
		expect(stamps(a)).not.toContain('look');
		const colors = Array.from({ length: 12 }, () => '777777');
		const before = [...b.edit.workbook.theme.colors];
		a.edit.setTheme({ colors });
		sync(a, b);
		for (const p of [a, b]) {
			expect(stamps(p)).toContain('look');
			expect(p.edit.workbook.theme.colors).toEqual(colors);
		}
		a.room.undo();
		sync(a, b);
		for (const p of [a, b]) {
			expect(p.edit.workbook.theme.colors).toEqual(before);
			expect(p.errors).toEqual([]);
		}
	});

	it('takes back each first change of a setting once the look is shared', async () => {
		const old = olderRoom(await file(), ['look']);
		const a = peer(await file(), old, 1);
		const b = peer(await file(), old, 2);
		const { majorFont } = a.edit.workbook.theme;
		b.edit.setTheme({ colors: Array.from({ length: 12 }, () => '777777') });
		sync(a, b);
		a.edit.setCalcMode('manual');
		a.edit.setTheme({ majorFont: 'Georgia' });
		sync(a, b);
		for (const p of [a, b]) {
			expect(p.edit.workbook.calcMode).toBe('manual');
			expect(p.edit.workbook.theme.majorFont).toBe('Georgia');
		}
		a.room.undo();
		a.room.undo();
		sync(a, b);
		for (const p of [a, b]) {
			expect(p.edit.workbook.calcMode).toBeUndefined();
			expect(p.edit.workbook.theme.majorFont).toBe(majorFont);
			expect(p.edit.workbook.theme.colors[0]).toBe('777777');
			expect(p.errors).toEqual([]);
		}
	});

	it('deletes for everyone a custom view that everybody opened with the file', async () => {
		// Excel has no custom views in a workbook with tables.
		const workbook = createWorkbook({ sheets: ['Data'] });
		createEditSession(workbook).addCustomView({ name: 'Plain' });
		const bytes = await saveXlsx(workbook);
		const old = olderRoom(await loadXlsx(bytes), ['look']);
		const a = peer(await loadXlsx(bytes), old, 1);
		const b = peer(await loadXlsx(bytes), old, 2);
		const names = (p: Peer) => (p.edit.workbook.customViews ?? []).map(({ name }) => name);
		expect([names(a), names(b)]).toEqual([['Plain'], ['Plain']]);
		a.edit.deleteCustomView(a.edit.workbook.customViews![0]!.guid);
		sync(a, b);
		expect([names(a), names(b)]).toEqual([[], []]);
		a.room.undo();
		sync(a, b);
		expect([names(a), names(b)]).toEqual([['Plain'], ['Plain']]);
	});

	it('does not bring back what a colleague deleted when the first edit is undone', async () => {
		const old = olderRoom(await file(), ['slicers']);
		const a = peer(await file((edit) => insertSlicer(edit)), old, 1);
		type(a);
		const b = peer(await file(), a, 2);
		b.edit.deleteSlicer('Category');
		sync(a, b);
		a.room.undo();
		sync(a, b);
		for (const p of [a, b]) expect(slicers(p)).toEqual([]);
	});

	it.each<[string, (edit: EditSession) => void]>([
		[
			'filtered',
			(edit) =>
				edit.setFilterCriteria(
					0,
					0,
					{ values: ['Fruit'] },
					edit.workbook.sheets[0]!.tables[0]!.name,
				),
		],
		[
			'given a row',
			(edit) => {
				edit.setCellInput(0, 3, 0, 'Nut');
				edit.setCellInput(0, 3, 1, '7');
				edit.resizeTable(0, 0, range('A1:B4'));
			},
		],
		['renamed', (edit) => edit.updateTable(0, 0, { name: 'Stock', displayName: 'Stock' })],
		['given another heading', (edit) => edit.setCellInput(0, 0, 1, 'Sum')],
		[
			'renamed while another table took its name',
			(edit) => {
				const { displayName: name } = edit.workbook.sheets[0]!.tables[0]!;
				edit.updateTable(0, 0, { name: 'Stock', displayName: 'Stock' });
				edit.setCellInput(0, 0, 4, 'Category');
				edit.setCellInput(0, 1, 4, 'Other');
				edit.createTable(0, range('E1:E2'), true);
				edit.updateTable(0, 1, { name, displayName: name });
			},
		],
	])('connects the slicer of a file to its table that was %s since', async (_name, change) => {
		const old = olderRoom(await file(), ['slicers'], change);
		const a = peer(await file((edit) => insertSlicer(edit)), old, 1);
		const b = peer(await file(), a, 2);
		for (const p of [a, b]) {
			const { workbook } = p.edit;
			const table = workbook.sheets[0]!.tables.find((t) => t.range.start.col === 0)!;
			expect(slicers(p)).toEqual(['Category']);
			expect(workbook.slicers!.caches[0]!.source).toMatchObject({
				kind: 'table',
				tableId: table.id,
			});
			expect([...p.errors, ...p.leftOut]).toEqual([]);
		}
		const saved = await loadXlsx(await saveXlsx(a.edit.workbook));
		expect(saved.slicers!.slicers).toHaveLength(1);
		expect(saved.slicers!.caches[0]!.source).toEqual(a.edit.workbook.slicers!.caches[0]!.source);
	});

	it.each<[string, readonly string[], number | undefined]>([
		['moved', ['Amount', 'Category'], 2],
		['renamed in its place', ['Kind', 'Amount'], 1],
		['gone', ['Town', 'People'], undefined],
	])('looks for the column of a slicer in a table whose column was %s', async (_name, to, id) => {
		const old = olderRoom(await file(), ['slicers']);
		const { parts, sheets } = sharedWorkbook(old.doc);
		const [key, entry] = [...parts.tables].find(([at]) => sheets.has(at.split('/')[0]!))!;
		const { i, d } = entry as { i: number; d: { columns: object[] } };
		old.doc.transact(() => {
			parts.tables.delete(key);
			parts.tables.set(`${key.split('/')[0]}/other`, {
				i,
				d: { ...d, columns: to.map((name, n) => ({ name, sourceId: n + 1 })) },
			});
			const cells = (sheets.get(key.split('/')[0]!) as Y.Map<Y.Map<unknown>>).get('cells')!;
			to.forEach((name, n) => cells.set('AB'[n] + '1', { v: name, t: 's' }));
		});
		const a = peer(await file((edit) => insertSlicer(edit)), old, 1);
		const { sheets: [data] = [], slicers: book } = a.edit.workbook;
		const source = book?.caches[0]?.source as { tableId: number; column: number } | undefined;
		const table = data!.tables.find((item) => item.id === source?.tableId);
		expect(table && source!.column).toBe(id);
		expect(a.errors).toEqual([]);
	});

	it('keeps the slicer of a table the room does not have yet beside one of its name', async () => {
		const old = olderRoom(await file(), ['parts', 'slicers']);
		const mine = await file((edit) => {
			edit.setCellInput(0, 0, 4, 'Category');
			edit.setCellInput(0, 1, 4, 'Mine');
			edit.createTable(0, range('E1:E2'), true);
			edit.insertSlicer(0, {
				kind: 'table',
				table: edit.workbook.sheets[0]!.tables[1]!.name,
				column: 'Category',
			});
		});
		const a = peer(mine, old, 1, false);
		const b = peer(await file((edit) => insertSlicer(edit)), old, 2);
		sync(a, b);
		/** The first column of the table each slicer filters. */
		const filters = ({ edit: { workbook } }: Peer) =>
			workbook.slicers!.caches.map(({ source }) =>
				source.kind === 'table'
					? workbook.sheets[0]!.tables.find(({ id }) => id === source.tableId)?.range.start.col
					: undefined,
			);
		expect(slicers(a)).toHaveLength(2);
		expect(filters(a).sort()).toEqual([0, 4]);
		expect(drawn(a, 'slicer')).toBe(2);
		a.gate(true);
		sync(a, b);
		for (const p of [a, b]) {
			expect(slicers(p)).toEqual(slicers(a));
			expect(filters(p).sort()).toEqual([0, 4]);
			expect(p.errors).toEqual([]);
		}
		const names = (await loadXlsx(await saveXlsx(b.edit.workbook))).slicers!;
		expect(new Set(names.slicers.map(({ name }) => name.toLowerCase())).size).toBe(2);
		expect(new Set(names.caches.map(({ name }) => name.toLowerCase())).size).toBe(2);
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
