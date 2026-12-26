import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { encodePng } from '../../drawingml/raster-encode';
import { parseRange } from '../address';
import { getCell } from '../cells';
import { createEditSession } from '../edit/session';
import type { EditSession } from '../edit/types';
import type { ImageObject, Workbook } from '../model';
import { loadXlsx } from '../read/load';
import { styleAt } from '../styles';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/save';
import { LEFT_OUT_MESSAGE } from '../../collab/refusal';
import { readSharedWorkbook, writeSharedWorkbook } from './adapter';
import { type WorkbookBinding, type WorkbookCollabHost, bindWorkbookSession } from './bind';
import { BOOK, childMap, MEDIA, sharedWorkbook } from './schema';
import { SETTING_KEYS } from './settings';

interface Peer {
	doc: Y.Doc;
	edit: EditSession;
	binding: WorkbookBinding;
	leftOut: string[];
}

function peer(workbook: Workbook, from?: Peer): Peer {
	const doc = new Y.Doc();
	if (from) Y.applyUpdate(doc, Y.encodeStateAsUpdate(from.doc));
	const host = {
		doc,
		synced: true,
		canWrite: () => true,
		on: () => () => undefined,
		updatePresence: () => undefined,
		peers: () => [],
	} as unknown as WorkbookCollabHost;
	const edit = createEditSession(workbook, { autoRowHeight: false });
	const leftOut: string[] = [];
	const binding = bindWorkbookSession(host, edit, {
		onLeftOut: (values) => leftOut.push(...values.map((v) => `${v.part}.${v.field}`)),
	});
	return { doc, edit, binding, leftOut };
}

function sync(...peers: Peer[]): void {
	for (const a of peers)
		for (const b of peers)
			if (a !== b) Y.applyUpdate(b.doc, Y.encodeStateAsUpdate(a.doc, Y.encodeStateVector(b.doc)));
}

/** Two peers on one room: the second adopts the first one's workbook. */
function pair(): [Peer, Peer] {
	const workbook = createWorkbook({ sheets: ['Sheet1', 'Sheet2'] });
	const a = peer(workbook);
	a.edit.setRangeValues(0, { row: 0, col: 0 }, [
		['Kind', 'Amount'],
		['keep', 10],
		['drop', 20],
		['keep', 30],
	]);
	const b = peer(createWorkbook(), a);
	return [a, b];
}

const sheet = (p: Peer, index = 0) => p.edit.workbook.sheets[index]!;
const range = (ref: string) => parseRange(ref)!;
const PNG = encodePng(2, 1, Uint8Array.of(200, 50, 50, 50, 50, 200));
const PNG2 = encodePng(1, 2, Uint8Array.of(10, 20, 30, 40, 50, 60));
const anchor = (row: number, col: number) => ({
	from: { row, col, rowOffset: 0, colOffset: 0 },
	to: { row: row + 2, col: col + 2, rowOffset: 0, colOffset: 0 },
});
const images = (p: Peer, index = 0): ImageObject[] =>
	sheet(p, index).drawings.filter((d): d is ImageObject => d.kind === 'image');

describe('sharing sheet settings', () => {
	it('shares the workbook reference style and restores it on collaboration undo', () => {
		const [a, b] = pair();
		a.edit.setReferenceStyle('R1C1');
		sync(a, b);
		expect(b.edit.workbook.refMode).toBe('R1C1');
		a.binding.undo();
		sync(a, b);
		expect(b.edit.workbook.refMode).toBe('A1');
	});

	it('shares auto filters with their criteria and keeps undo per user', () => {
		const [a, b] = pair();
		a.edit.setAutoFilter(0, range('A1:B4'));
		a.edit.filterColumn(0, 0, ['keep']);
		sync(a, b);
		expect(sheet(b).autoFilter).toEqual(sheet(a).autoFilter);
		expect(sheet(b).autoFilter?.columns?.[0]?.values).toEqual(['keep']);
		expect(sheet(b).rowInfo.get(2)?.hidden).toBe(true);
		// A concurrent page setup edit survives the other peer's undo of its filter.
		b.edit.setPageSetup(0, { orientation: 'landscape' });
		a.binding.undo();
		a.binding.undo();
		sync(a, b);
		for (const p of [a, b]) {
			expect(sheet(p).autoFilter).toBeUndefined();
			expect(sheet(p).pageSetup?.orientation).toBe('landscape');
		}
	});

	it('merges concurrent frozen panes and view flags, keeping zoom and scroll local', () => {
		const [a, b] = pair();
		a.edit.setFreeze(0, { rows: 1, cols: 0 });
		b.edit.setSheetView(0, { showGridLines: false });
		b.edit.setViewState(0, { zoom: 150 });
		sync(a, b);
		for (const p of [a, b]) {
			expect(sheet(p).view.freeze).toEqual({ rows: 1, cols: 0 });
			expect(sheet(p).view.showGridLines).toBe(false);
		}
		expect(sheet(a).view.zoom).toBe(100);
		expect(sheet(b).view.zoom).toBe(150);
		// The same setting edited at once settles on one value everywhere.
		a.edit.setFreeze(0, { rows: 5, cols: 0, start: { row: 49, col: 0 } });
		sync(a, b);
		expect(sheet(b).view.freeze).toEqual({ rows: 5, cols: 0, start: { row: 49, col: 0 } });
		a.edit.setFreeze(0, { rows: 2, cols: 1 });
		b.edit.setFreeze(0, { rows: 3, cols: 0 });
		sync(a, b);
		expect(sheet(a).view.freeze).toEqual(sheet(b).view.freeze);
		expect(b.binding.undo()).toBe(true);
		sync(a, b);
		expect(sheet(a).view.freeze).toEqual(sheet(b).view.freeze);
	});

	it('turns a sheet right to left for everyone, and back with the undo of who did it', () => {
		const [a, b] = pair();
		a.edit.setSheetView(0, { rightToLeft: true });
		sync(a, b);
		expect(sheet(b).view.rightToLeft).toBe(true);
		b.edit.setCellInput(0, 0, 0, 'x');
		sync(a, b);
		expect(a.binding.undo()).toBe(true);
		sync(a, b);
		for (const p of [a, b]) {
			expect(sheet(p).view.rightToLeft).toBe(false);
			expect(getCell(sheet(p), 0, 0)?.value).toBe('x');
		}
	});

	it('shares the text direction of a cell, and its undo', () => {
		const [a, b] = pair();
		const at = { row: 0, col: 0 };
		const order = (p: Peer) =>
			styleAt(p.edit.workbook, getCell(sheet(p), 0, 0)?.styleId).alignment?.readingOrder;
		a.edit.setCellInput(0, 0, 0, 'x');
		a.edit.applyStyle(0, [{ start: at, end: at }], { alignment: { readingOrder: 2 } });
		sync(a, b);
		expect([order(a), order(b)]).toEqual([2, 2]);
		a.binding.undo();
		sync(a, b);
		expect([order(a), order(b)]).toEqual([undefined, undefined]);
	});

	it('keeps the start of frozen panes when an older editor writes them without it', () => {
		const [a, b] = pair();
		const start = { row: 49, col: 0 };
		a.edit.setFreeze(0, { rows: 5, cols: 0, start });
		sync(a, b);
		const sheets = sharedWorkbook(b.doc).sheets;
		const props = childMap(childMap(sheets, [...sheets.keys()][0]!)!, 'props')!;
		// The entry such an editor knows and writes back holds the two counts only.
		expect(props.get('freeze')).toEqual({ rows: 5, cols: 0 });
		expect(props.get('freezeStart')).toEqual({ row: 49, col: 0, rows: 5, cols: 0 });
		b.doc.transact(() => props.set('freeze', { rows: 5, cols: 0 }));
		sync(a, b);
		expect(sheet(a).view.freeze).toEqual({ rows: 5, cols: 0, start });
		// It freezes other rows and leaves the start it does not know: that one is not used.
		b.doc.transact(() => props.set('freeze', { rows: 2, cols: 0 }));
		sync(a, b);
		for (const p of [a, b]) expect(sheet(p).view.freeze).toEqual({ rows: 2, cols: 0 });
		a.edit.setFreeze(0, { rows: 2, cols: 0, start });
		sync(a, b);
		expect(sheet(b).view.freeze).toEqual({ rows: 2, cols: 0, start });
		a.edit.setFreeze(0, { rows: 2, cols: 0 });
		sync(a, b);
		expect(sheet(b).view.freeze).toEqual({ rows: 2, cols: 0 });
		expect(props.has('freezeStart')).toBe(false);
	});

	it('settles frozen panes and a split set at once on the frozen panes everywhere', () => {
		const [a, b] = pair();
		a.edit.setFreeze(0, { rows: 2, cols: 0 });
		b.edit.setSplit(0, { x: 1200, y: 900 });
		sync(a, b);
		sync(a, b);
		for (const p of [a, b]) {
			expect(sheet(p).view.freeze).toEqual({ rows: 2, cols: 0 });
			expect(sheet(p).view.split).toBeUndefined();
		}
	});

	it('shares scaling and margins of the page setup', () => {
		const [a, b] = pair();
		const margins = { left: 0.5, right: 0.5, top: 1, bottom: 1, header: 0.3, footer: 0.3 };
		a.edit.setPageSetup(0, { scale: 80, fitToWidth: 1, margins, differentFirst: true });
		sync(a, b);
		expect(sheet(b).pageSetup).toEqual(sheet(a).pageSetup);
		expect(b.leftOut).toEqual([]);
	});

	it('shares split sizes but not the split scroll position', () => {
		const [a, b] = pair();
		a.edit.setSplit(0, { x: 1200, y: 900, topLeft: { row: 5, col: 5 } }, { row: 9, col: 9 });
		sync(a, b);
		expect(sheet(b).view.split).toEqual({ x: 1200, y: 900 });
		expect(sheet(b).view.topLeft).toBeUndefined();
	});

	it('shares page setup, print options and sheet protection per setting', () => {
		const [a, b] = pair();
		a.edit.setPageSetup(0, { paperSize: 9, header: '&CReport' });
		b.edit.setPrintOptions(0, { gridLines: true });
		b.edit.setSheetProtection(1, { sheet: true, allow: ['sort'] }, 'pw');
		sync(a, b);
		for (const p of [a, b]) {
			expect(sheet(p).pageSetup).toMatchObject({ paperSize: 9, header: '&CReport' });
			expect(sheet(p).printOptions).toEqual({ gridLines: true });
			expect(sheet(p, 1).protection).toEqual(sheet(b, 1).protection);
			expect(sheet(p, 1).protection?.sheet).toBe(true);
		}
		expect(b.binding.undo()).toBe(true);
		sync(a, b);
		for (const p of [a, b]) {
			expect(sheet(p, 1).protection).toBeUndefined();
			expect(sheet(p).printOptions).toEqual({ gridLines: true });
			expect(sheet(p).pageSetup?.paperSize).toBe(9);
		}
	});

	it('leaves out malformed settings and keeps the local value', () => {
		const [a, b] = pair();
		a.edit.setSheetProtection(0, { sheet: true });
		sync(a, b);
		const props = (sharedWorkbook(a.doc).sheets.get(b.binding.sheetKey(0)!) as Y.Map<unknown>).get(
			'props',
		) as Y.Map<unknown>;
		a.doc.transact(() => {
			props.set('prot', { sheet: true, modernHash: { algorithmName: 'SHA-512', spinCount: 1e12 } });
			props.set('grid', 'no');
			props.set('page', { header: 'x'.repeat(10_000) });
		}, 'test');
		sync(a, b);
		expect(sheet(b).protection).toEqual({ sheet: true });
		expect(sheet(b).view.showGridLines).toBe(true);
		expect(sheet(b).pageSetup).toBeUndefined();
		expect(b.leftOut).toEqual(['settings.grid', 'settings.page', 'settings.prot']);
	});

	it.each(['toString', 'valueOf'])('knows no page setting %s', (name) => {
		const [a, b] = pair();
		const props = (sharedWorkbook(a.doc).sheets.get(b.binding.sheetKey(0)!) as Y.Map<unknown>).get(
			'props',
		) as Y.Map<unknown>;
		a.doc.transact(() => props.set('page', { [name]: 1 }), 'test');
		sync(a, b);
		expect(sheet(b).pageSetup).toBeUndefined();
		expect(b.leftOut).toEqual(['settings.page']);
		b.edit.setCellInput(0, 0, 0, 'still here');
		sync(a, b);
		expect(getCell(sheet(a), 0, 0)?.value).toBe('still here');
	});

	it('leaves the settings of a room written by an older build alone', () => {
		const writer = createWorkbook();
		const doc = new Y.Doc();
		writeSharedWorkbook(doc, writer);
		const shared = sharedWorkbook(doc);
		doc.transact(() => {
			shared.meta.delete('settings');
			for (const [, map] of shared.sheets) {
				const props = (map as Y.Map<unknown>).get('props') as Y.Map<unknown>;
				for (const key of SETTING_KEYS) props.delete(key);
			}
			for (const key of [...shared.book.keys()]) shared.book.delete(key);
		});
		const base = createWorkbook();
		base.sheets[0]!.view.freeze = { rows: 2, cols: 0 };
		base.properties = { title: 'Mine' };
		const read = readSharedWorkbook(doc, base);
		expect(read.sheets[0]!.view.freeze).toEqual({ rows: 2, cols: 0 });
		expect(read.properties.title).toBe('Mine');
	});
});

describe('sharing workbook settings', () => {
	it('merges document properties and structure protection, with undo per user', () => {
		const [a, b] = pair();
		a.edit.setDocumentProperties({ title: 'Budget', creator: 'Ann' });
		b.edit.setWorkbookProtection(true, 'secret');
		sync(a, b);
		for (const p of [a, b]) {
			expect(p.edit.workbook.properties).toMatchObject({ title: 'Budget', creator: 'Ann' });
			expect(p.edit.workbook.structureLocked).toBe(true);
			expect(p.edit.workbook.workbookPasswordHash).toBe(b.edit.workbook.workbookPasswordHash);
		}
		expect(a.binding.undo()).toBe(true);
		sync(a, b);
		for (const p of [a, b]) {
			expect(p.edit.workbook.properties.title).toBeUndefined();
			expect(p.edit.workbook.structureLocked).toBe(true);
		}
	});

	it('keeps custom properties held as XML on the peer that read them', () => {
		const [a, b] = pair();
		a.edit.setDocumentProperties({
			custom: [
				{ name: 'Client', type: 'lpwstr', value: 'Contoso' },
				{ name: 'Blob', type: 'raw', xml: '<vt:i8>5</vt:i8>' },
			],
		});
		sync(a, b);
		expect(b.edit.workbook.properties.custom).toEqual([
			{ name: 'Client', type: 'lpwstr', value: 'Contoso' },
		]);
		expect(a.edit.workbook.properties.custom).toHaveLength(2);
		const book = b.doc.getMap(BOOK).get('props') as { custom: unknown[] };
		expect(book.custom).toHaveLength(1);
	});
});

describe('sharing floating pictures', () => {
	it('shares inserted pictures, their moves and deletes, storing the bytes once', () => {
		const [a, b] = pair();
		a.edit.addImage(0, PNG, 'image/png', anchor(1, 1), 'Logo');
		sync(a, b);
		const [picture] = images(b);
		expect(picture).toMatchObject({ name: 'Logo', contentType: 'image/png', anchor: anchor(1, 1) });
		expect(b.edit.workbook.source?.parts.get(picture!.partName)).toEqual(PNG);
		expect(b.doc.getMap(MEDIA).size).toBe(1);
		// A move and a concurrent second insert both survive.
		b.edit.setDrawingAnchor(0, sheet(b).drawings.indexOf(picture!), anchor(4, 4));
		a.edit.addImage(0, PNG2, 'image/png', anchor(8, 0), 'Second');
		sync(a, b);
		for (const p of [a, b])
			expect(images(p).map((i) => [i.name, i.anchor.from.row])).toEqual([
				['Logo', 4],
				['Second', 8],
			]);
		expect(a.binding.undo()).toBe(true);
		sync(a, b);
		for (const p of [a, b]) expect(images(p).map((i) => i.name)).toEqual(['Logo']);
		b.edit.deleteDrawing(0, sheet(b).drawings.indexOf(images(b)[0]!));
		sync(a, b);
		expect(images(a)).toEqual([]);
	});

	it('keeps a picture the room cannot carry on its own peer', () => {
		const [a, b] = pair();
		const bmp = Uint8Array.of(0x42, 0x4d, 1, 2, 3, 4);
		a.edit.addImage(0, bmp, 'image/bmp', anchor(0, 0), 'Bitmap');
		a.edit.addImage(0, PNG, 'image/png', anchor(5, 0), 'Shared');
		sync(a, b);
		expect(images(a).map((i) => i.name)).toEqual(['Bitmap', 'Shared']);
		expect(images(b).map((i) => i.name)).toEqual(['Shared']);
	});

	it('refuses a picture whose bytes do not match its hash', () => {
		const [a, b] = pair();
		a.edit.addImage(0, PNG, 'image/png', anchor(0, 0), 'Logo');
		sync(a, b);
		const shared = sharedWorkbook(a.doc);
		const [key, entry] = [...shared.parts.pictures.entries()][0]!;
		a.doc.transact(() => {
			shared.parts.pictures.set(key, {
				...(entry as object),
				d: { ...(entry as { d: object }).d, h: 'f'.repeat(64) },
			});
		}, 'test');
		sync(a, b);
		expect(images(b)).toEqual([]);
		expect(b.leftOut).toContain('pictures.entry');
	});
});

describe('settings of files Excel and openpyxl saved', () => {
	it.each([
		'excel-features.xlsx',
		'excel-custom-views.xlsx',
		'excel-header-images.xlsx',
		'excel-view-zooms.xlsx',
		'openpyxl-features.xlsx',
	])('%s travels through a room without loss', async (name) => {
		const bytes = new Uint8Array(readFileSync(new URL(`../__fixtures__/${name}`, import.meta.url)));
		const source = await loadXlsx(bytes);
		const doc = new Y.Doc();
		writeSharedWorkbook(doc, source);
		const read = readSharedWorkbook(doc);
		expect(read.warnings).not.toContain(LEFT_OUT_MESSAGE);
		expect(read.properties).toEqual(source.properties);
		read.sheets.forEach((sheet, index) => {
			const from = source.sheets[index]!;
			expect(sheet.autoFilter).toEqual(from.autoFilter);
			expect(sheet.pageSetup).toEqual(from.pageSetup);
			expect(sheet.printOptions).toEqual(from.printOptions);
			expect(sheet.protection).toEqual(from.protection);
			expect(sheet.view.freeze).toEqual(from.view.freeze);
			expect(sheet.view.showGridLines).toBe(from.view.showGridLines);
		});
	});
});

describe('settings round trip', () => {
	it('saves what a collaborator shared and opens it again', async () => {
		const [a, b] = pair();
		a.edit.setAutoFilter(0, range('A1:B4'));
		a.edit.setFreeze(0, { rows: 1, cols: 1 });
		a.edit.setPageSetup(0, { orientation: 'landscape', printArea: range('A1:B4') });
		a.edit.setSheetProtection(1, { sheet: true });
		a.edit.setDocumentProperties({ title: 'Shared' });
		a.edit.addImage(0, PNG, 'image/png', anchor(6, 3), 'Logo');
		sync(a, b);
		const reopened = await loadXlsx(await saveXlsx(b.edit.workbook));
		const first = reopened.sheets[0]!;
		expect(first.autoFilter?.range).toEqual(range('A1:B4'));
		expect(first.view.freeze).toEqual({ rows: 1, cols: 1 });
		expect(first.pageSetup?.orientation).toBe('landscape');
		expect(reopened.sheets[1]!.protection?.sheet).toBe(true);
		expect(reopened.properties.title).toBe('Shared');
		const picture = first.drawings.find((d): d is ImageObject => d.kind === 'image');
		expect(picture?.anchor.from).toMatchObject({ row: 6, col: 3 });
		expect(reopened.source?.parts.get(picture!.partName)).toEqual(PNG);
	});
});
