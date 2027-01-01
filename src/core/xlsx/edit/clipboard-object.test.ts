import { expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { embeddableOfficePackageFormat } from '../../opc/index';
import { MAX_COL } from '../address';
import { anchorToPixelBox, pixelBoxToAnchor } from '../layout/anchors';
import { createGridMetrics } from '../layout/metrics';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { createEditSession } from './session';

const png = encodePng(1, 1, Uint8Array.of(20, 45, 123));
const gif = Uint8Array.from(atob('R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw=='), (c) =>
	c.charCodeAt(0),
);

async function fixture() {
	const book = createWorkbook({ sheets: ['From', 'To'] });
	const source = book.sheets[0]!;
	const bytes = await saveXlsx(createWorkbook({ sheets: ['Snapshot'] }));
	const anchor = pixelBoxToAnchor(source, { x: 31, y: 45, w: 170, h: 92 }, undefined, 'twoCell');
	createEditSession(book).insertLocalObject(0, {
		kind: 'object',
		name: 'Report.xlsx',
		format: embeddableOfficePackageFormat('xlsx')!,
		anchor,
		preview: png,
		bytes,
		showContent: true,
	});
	const original = source.drawings[0]!;
	if (original.kind !== 'embeddedObject') throw new Error('Missing document');
	original.properties = { altText: 'Sales & expenses', print: '0' };
	// Imported objects can have a non-PNG preview and retained markup with old relationship IDs.
	original.previewPartName = 'xl/media/report.gif';
	original.previewContentType = 'image/gif';
	book.source!.parts.set(original.previewPartName, gif);
	const reopened = await loadXlsx(await saveXlsx(book));
	return { book: reopened, bytes, session: createEditSession(reopened) };
}

it('copies a two-cell object across zoom levels and reading directions without reusing source parts', async () => {
	const { book, bytes, session } = await fixture();
	const [source, target] = book.sheets;
	source!.view.zoom = 200;
	target!.view.zoom = 75;
	target!.view.rightToLeft = true;
	target!.defaultRowHeight = 24;
	const paste = session.copyEmbeddedObject(0, 0);
	expect(session.canUndo()).toBe(false);
	const cell = { row: 5, col: 3 };
	paste(1, cell);
	paste(1, { drawing: 0 });
	session.deleteDrawing(0, 0);
	session.replaceEmbeddedObject(1, 0, { bytes: await saveXlsx(createWorkbook()), preview: png });
	const saved = await loadXlsx(await saveXlsx(book));
	const ws = saved.sheets[1]!;
	const [edited, copy] = ws.drawings;
	expect(saved.sheets[0]!.drawings).toHaveLength(0);
	if (copy?.kind !== 'embeddedObject' || edited?.kind !== 'embeddedObject')
		throw new Error('Missing copies');
	expect(copy).toMatchObject({
		name: 'Report.xlsx',
		showContent: true,
		previewContentType: 'image/gif',
		properties: { altText: 'Sales & expenses', print: '0' },
	});
	expect(edited.partName).not.toBe(copy.partName);
	expect(edited.previewPartName).not.toBe(copy.previewPartName);
	expect(saved.source!.parts.get(copy.partName)).toEqual(bytes);
	expect(saved.source!.parts.get(copy.previewPartName)).toEqual(gif);
	expect(saved.source!.parts.get(edited.previewPartName)).toEqual(png);
	expect(ws.view.rightToLeft).toBe(true);
	const grid = createGridMetrics(ws, { zoom: 100, rightToLeft: ws.view.rightToLeft });
	expect(edited.anchor.from).toMatchObject({ ...cell, rowOffset: 0, colOffset: 0 });
	expect(copy.anchor.to).toBeDefined();
	const box = anchorToPixelBox(ws, edited.anchor, grid);
	expect(box).toMatchObject({ w: 170, h: 92 });
	expect(anchorToPixelBox(ws, copy.anchor, grid)).toEqual({ ...box, x: box.x - 16, y: box.y + 16 });
});

it('preserves the size Excel 16 records when a duplicate crosses a fractional-height row', async () => {
	const { book, session } = await fixture();
	const sheet = book.sheets[0]!;
	sheet.defaultRowHeight = 14.5;
	// Excel 16 saved this two-cell anchor. Its duplicate starts 12 points further along
	// each axis. The final row offset is 6.5 points, even at a zoom that rounds each row.
	sheet.drawings[0]!.anchor = {
		from: { row: 2, col: 1, colOffset: 0, rowOffset: 0 },
		to: { row: 5, col: 3, colOffset: 152400, rowOffset: 114300 },
	};
	session.copyEmbeddedObject(0, 0)(0, { drawing: 0 });
	const reopened = await loadXlsx(await saveXlsx(book));
	expect(reopened.sheets[0]!.drawings[1]!.anchor).toEqual({
		from: { row: 2, col: 1, colOffset: 152400, rowOffset: 152400 },
		to: { row: 6, col: 3, colOffset: 304800, rowOffset: 82550 },
	});
});

it('rejects missing content, bad indices and invalid cells without creating history or parts', async () => {
	const { book, session } = await fixture();
	const original = book.sheets[0]!.drawings[0]!;
	if (original.kind !== 'embeddedObject') throw new Error('Missing document');
	const paste = session.copyEmbeddedObject(0, 0);
	const names = [...book.source!.parts.keys()];
	expect(() => session.copyEmbeddedObject(0, -1)).toThrow(RangeError);
	expect(() => paste(1, { drawing: 0 })).toThrow(RangeError);
	expect(() => paste(1, { row: -1, col: 2 })).toThrow(RangeError);
	expect(() => paste(1, { row: 1, col: MAX_COL + 1 })).toThrow(RangeError);
	expect(() => paste(1, { row: 1.5, col: 3 })).toThrow(RangeError);
	expect([...book.source!.parts.keys()]).toEqual(names);
	original.progId = 'Package';
	expect(() => session.copyEmbeddedObject(0, 0)).toThrow(RangeError);
	original.progId = 'Excel.Sheet.12';
	book.source!.parts.delete(original.previewPartName);
	expect(() => session.copyEmbeddedObject(0, 0)).toThrow(RangeError);
	expect(session.canUndo()).toBe(false);
	expect(book.sheets[1]!.drawings).toEqual([]);
});
