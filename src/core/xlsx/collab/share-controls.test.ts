// Form controls in a shared workbook: the control travels as checked data, its state is the cell it
// is linked to, and the markup and macro of a file stay with whoever opened it.
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { beforeAll, describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import { anchorToPixelBox } from '../layout/anchors';
import { controlStateIn } from '../layout/form-control-link';
import { createGridMetrics } from '../layout/metrics';
import type { DrawingAnchor, FormControlObject, Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { type Peer, peer, sync } from './test-support/peers';

let bytes: Uint8Array;
beforeAll(() => {
	bytes = new Uint8Array(
		readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', 'excel-shapes.xlsx')),
	);
});

const bookOf = (p: Peer | Workbook): Workbook => ('edit' in p ? p.edit.workbook : p);
const controls = (p: Peer | Workbook, sheet = 0): FormControlObject[] =>
	(bookOf(p).sheets[sheet]?.drawings ?? []).filter(
		(d): d is FormControlObject => d.kind === 'formControl',
	);
const named = (p: Peer | Workbook, name: string): FormControlObject => {
	const control = controls(p).find((d) => d.name === name);
	if (!control) throw new Error(`No control ${name}`);
	return control;
};
const indexOf = (p: Peer, name: string): number =>
	bookOf(p).sheets[0]?.drawings.indexOf(named(p, name)) ?? -1;
const checked = (p: Peer | Workbook, name: string) =>
	controlStateIn(bookOf(p), 0, controls(p), named(p, name)).state.checked;
const saved = async (p: Peer): Promise<Workbook> => loadXlsx(await saveXlsx(bookOf(p)));
const place = (row: number, col: number): DrawingAnchor => ({
	from: { row, col, rowOffset: 0, colOffset: 0 },
	to: { row: row + 4, col: col + 2, rowOffset: 0, colOffset: 0 },
});

/** Whoever opened the file, someone with an empty workbook, and someone with the file too. */
async function room(): Promise<[Peer, Peer, Peer]> {
	const a = peer(await loadXlsx(bytes), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	const c = peer(await loadXlsx(bytes), a, 3);
	sync(a, b, c);
	return [a, b, c];
}

describe('sharing form controls', () => {
	it('gives everyone the controls of a file, also in the file they save', async () => {
		const [a, b] = await room();
		const view = (p: Peer | Workbook) =>
			controls(p).map((control) => [
				control.controlType,
				control.name,
				control.caption ?? '',
				control.linkedCell,
				control.listRange,
				control.max,
				control.firstButton,
			]);
		expect(view(a)).toHaveLength(9);
		expect(view(b)).toEqual(view(a));
		expect(view(await saved(b))).toEqual(view(a));
		expect(b.leftOut).toEqual([]);
	});

	it('shows a check box that someone presses to everyone, and writes a cell only', async () => {
		const [a, b, c] = await room();
		expect([a, b, c].map((p) => checked(p, 'Check Box 1'))).toEqual(Array(3).fill('checked'));
		let writes = 0;
		b.doc.getMap('xlsx:controls').observe(() => writes++);
		b.edit.setCellValue(0, 0, 2, false);
		sync(a, b, c);
		for (const p of [a, b, c]) {
			expect(checked(p, 'Check Box 1')).toBe('unchecked');
			expect(checked(await saved(p), 'Check Box 1')).toBe('unchecked');
			expect(p.errors).toEqual([]);
		}
		expect(writes).toBe(0);
	});

	it('moves links and lists with inserted rows while someone moves a control', async () => {
		const [a, b, c] = await room();
		a.edit.insertRows(0, 0, 2);
		b.edit.setDrawingAnchor(0, indexOf(b, 'Spinner 7'), place(30, 3));
		sync(a, b, c);
		for (const p of [a, b, c])
			for (const book of [bookOf(p), await saved(p)]) {
				expect(named(book, 'Check Box 1').linkedCell).toBe('$C$3');
				expect(named(book, 'Drop Down 4').listRange).toBe('$A$4:$A$6');
				expect(named(book, 'Spinner 7').anchor.from.col).toBe(3);
			}
		// The control part of the file is still the one that is saved.
		expect(named(a, 'Check Box 1').sourceXml).not.toBe('');
		expect(named(a, 'Check Box 1').vmlOnly).toBeUndefined();
	});

	it('keeps how a control goes with the cells, on screen and in the file of each', async () => {
		const workbook = await loadXlsx(bytes);
		named(workbook, 'Option Button 2').editAs = 'absolute';
		const a = peer(workbook, undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		const fits = (p: Peer | Workbook) =>
			['Check Box 1', 'Option Button 2', 'Button 6'].map((name) => named(p, name).editAs);
		const sizes = (p: Peer | Workbook) =>
			['Check Box 1', 'Option Button 2', 'Button 6'].map((name) => {
				const sheet = bookOf(p).sheets[0]!;
				const grid = createGridMetrics(sheet, { zoom: 100 });
				return Math.round(anchorToPixelBox(sheet, named(p, name).anchor, grid, 0).h);
			});
		expect(fits(b)).toEqual(['oneCell', 'absolute', undefined]);
		const before = sizes(a);
		b.edit.insertRows(0, named(b, 'Check Box 1').anchor.from.row + 1, 2);
		sync(a, b);
		expect(sizes(a)).toEqual(sizes(b));
		expect(sizes(a).slice(0, 2)).toEqual(before.slice(0, 2));
		expect(sizes(a)[2]).toBeGreaterThan(before[2]!);
		const file = await saved(b);
		expect(fits(file)).toEqual(fits(b));
		expect(sizes(file)).toEqual(sizes(b));
		expect(b.leftOut).toEqual([]);
	});

	it('meets a room, and a move, of a release that does not know how a control goes', async () => {
		const first = peer(await loadXlsx(bytes), undefined, 9);
		first.room.dispose();
		const map = first.doc.getMap<Record<string, unknown>>('xlsx:controls');
		const fits = [...map.keys()].filter((key) => key.endsWith('~'));
		expect(fits).toHaveLength(7);
		// What such a release reads: an entry without one more field, which it would refuse.
		for (const key of fits) expect(map.get(key.slice(0, -1))).not.toHaveProperty('editAs');
		first.doc.transact(() => fits.forEach((key) => map.delete(key)));
		const b = peer(createWorkbook(), first, 2);
		expect(named(b, 'Check Box 1').editAs).toBeUndefined();
		const a = peer(await loadXlsx(bytes), first, 1);
		expect(named(a, 'Check Box 1')).toMatchObject({ editAs: 'oneCell', shapeId: 1025 });
		expect(named(a, 'Check Box 1').sourceXml).not.toBe('');
		// Whoever has the file brings it, and not as an edit that can be undone.
		sync(a, b);
		expect(a.room.canUndo()).toBe(false);
		a.edit.insertRows(0, 0, 1);
		a.room.undo();
		sync(a, b);
		expect(named(b, 'Check Box 1').editAs).toBe('oneCell');
		expect(controls(b)).toHaveLength(9);
		// Such a release writes the place without it.
		const key = [...map.keys()].find((name) => map.get(name)?.name === 'Check Box 1') ?? '';
		const shared = a.doc.getMap<Record<string, unknown>>('xlsx:controls');
		const old = { i: shared.get(`${key}@`)?.i, a: place(40, 2) };
		a.doc.transact(() => shared.set(`${key}@`, old));
		sync(a, b);
		for (const p of [a, b])
			expect(named(p, 'Check Box 1')).toMatchObject({ editAs: 'oneCell', anchor: place(40, 2) });
	});

	it('has each control once when an earlier release begins to share them too', async () => {
		const first = peer(await loadXlsx(bytes), undefined, 9);
		first.room.dispose();
		first.doc.transact(() => {
			first.doc.getMap('xlsx:meta').delete('controls');
			first.doc.getMap('xlsx:controls').clear();
		});
		const a = peer(await loadXlsx(bytes), first, 1);
		// Such a release makes this key of the same check box.
		const keys = [...a.doc.getMap<object>('xlsx:controls').keys()];
		expect(keys.map((key) => key.split('/')[1])).toContain('=4xpi1yp4jl');
		const other = await loadXlsx(bytes);
		for (const control of controls(other)) delete control.editAs;
		const b = peer(other, first, 2);
		sync(a, b);
		for (const p of [a, b]) {
			expect(controls(p)).toHaveLength(9);
			expect(named(p, 'Check Box 1').editAs).toBe('oneCell');
		}
	});

	it('keeps a control of which a later release says something else', async () => {
		const [a, b, c] = await room();
		const map = a.doc.getMap<Record<string, unknown> | string>('xlsx:controls');
		const key = [...map.entries()].find(
			([, entry]) => typeof entry === 'object' && entry.name === 'Check Box 1',
		)?.[0];
		a.doc.transact(() => map.set(`${key}~`, 'later'));
		sync(a, b, c);
		b.edit.insertRows(0, 0, 1);
		c.edit.setDrawingAnchor(0, indexOf(c, 'Check Box 1'), place(30, 3));
		sync(a, b, c);
		for (const p of [a, b, c]) {
			expect(controls(p)).toHaveLength(9);
			expect(p.leftOut).toEqual([]);
			expect(p.doc.getMap('xlsx:controls').get(`${key}~`)).toBe('later');
		}
	});

	it('keeps the size for everyone while someone shows a view that hides its rows', async () => {
		const [a, b, c] = await room();
		const height = (p: Peer): number => {
			const sheet = bookOf(p).sheets[0]!;
			const grid = createGridMetrics(sheet, { zoom: 100 });
			return Math.round(anchorToPixelBox(sheet, named(p, 'Check Box 1').anchor, grid, 0).h);
		};
		const before = height(b);
		a.edit.setAutoFilter(0, { start: { row: 0, col: 0 }, end: { row: 40, col: 1 } });
		a.edit.showNamedSheetView(0, a.edit.saveNamedSheetView(0, 'Mine'));
		a.edit.filterColumn(0, 0, ['nothing like it']);
		sync(a, b, c);
		expect(height(b)).toBe(before);
		a.edit.insertRows(0, named(a, 'Check Box 1').anchor.from.row + 1, 2);
		a.edit.showNamedSheetView(0);
		sync(a, b, c);
		for (const p of [a, b, c]) expect(height(p)).toBe(before);
	});

	it('brings a deleted control back with its markup when that is undone', async () => {
		const [a, b, c] = await room();
		b.edit.deleteDrawing(0, indexOf(b, 'Check Box 1'));
		sync(a, b, c);
		for (const p of [a, b, c]) expect(controls(p)).toHaveLength(8);
		b.room.undo();
		sync(a, b, c);
		for (const p of [a, b, c]) expect(controls(await saved(p))).toHaveLength(9);
		expect(named(a, 'Check Box 1').sourceXml).not.toBe('');
	});

	it('saves received controls beside a note, and those of a copied sheet', async () => {
		const [a, b, c] = await room();
		b.edit.setComment(0, { row: 1, col: 1 }, 'Hello', 'Ana');
		b.edit.duplicateSheet(0);
		sync(a, b, c);
		for (const p of [a, b, c]) {
			const book = await saved(p);
			expect([controls(book), controls(book, 1)].map((list) => list.length)).toEqual([9, 9]);
			expect(book.sheets[0]?.comments).toHaveLength(1);
			expect(p.errors).toEqual([]);
		}
	});

	it('follows the name of another sheet in a link', async () => {
		const workbook = await loadXlsx(bytes);
		createEditSession(workbook).addSheet('Other');
		named(workbook, 'Check Box 1').linkedCell = 'Other!$A$1';
		const a = peer(workbook, undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		expect(named(b, 'Check Box 1').linkedCell).toBe('Other!$A$1');
		a.edit.renameSheet(1, 'Second one');
		sync(a, b);
		expect(named(b, 'Check Box 1').linkedCell).toBe("'Second one'!$A$1");
	});

	it('keeps the macro of a button with whoever has the file', async () => {
		const workbook = await loadXlsx(bytes);
		named(workbook, 'Button 6').assignedMacro = 'Mine';
		const a = peer(workbook, undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		expect(named(b, 'Button 6').assignedMacro).toBeUndefined();
		expect(JSON.stringify([...a.doc.getMap('xlsx:controls').values()])).not.toContain('Mine');
		b.edit.setDrawingAnchor(0, indexOf(b, 'Button 6'), place(2, 8));
		sync(a, b);
		expect(named(a, 'Button 6')).toMatchObject({ assignedMacro: 'Mine', anchor: place(2, 8) });
	});
});

const HOSTILE: [string, object][] = [
	['markup', { sourceXml: '<x/>' }],
	['a macro', { assignedMacro: 'Auto_Open' }],
	['a link to another file', { linkedCell: '[1]Sheet1!A1' }],
	['a link to a program', { linkedCell: "cmd|'/c calc'!A1" }],
	['a link to a program without quotes', { linkedCell: 'cmd|x!A1' }],
	['a link to a path', { linkedCell: "'\\\\host\\share\\book.xlsx'!Name" }],
	['a formula for a list', { listRange: 'A1+HYPERLINK("x")' }],
	['a type nobody knows', { controlType: 'constructor' }],
	['an ActiveX control', { activeX: true }],
	['a number no file can hold', { value: 1e99 }],
	['text XML cannot carry', { caption: '\u0001' }],
	['a shape id', { shapeId: 3 }],
	['a way to go with the cells nobody knows', { editAs: '<x:Evil/>' }],
];

describe('controls a peer made up', () => {
	it.each(HOSTILE)('leaves out one with %s', async (_what, change) => {
		const [a, b] = await room();
		const map = a.doc.getMap<object>('xlsx:controls');
		const key = [...map.keys()].find((name) => !name.endsWith('@')) ?? '';
		const evil = `${key.split('/')[0]}/evil`;
		a.doc.transact(() => {
			map.set(evil, { ...map.get(key), name: 'Evil', ...change });
			map.set(`${evil}@`, map.get(`${key}@`) ?? {});
		});
		sync(a, b);
		expect(controls(b)).toHaveLength(9);
		expect(b.leftOut).toContain('controls.entry');
		expect(b.errors).toEqual([]);
		b.edit.deleteDrawing(0, indexOf(b, 'Spinner 7'));
		expect(b.doc.getMap('xlsx:controls').has(evil)).toBe(true);
	});
});
