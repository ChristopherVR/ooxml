import { describe, expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { embeddableOfficePackageFormat, MAX_LOCAL_OBJECT_BYTES } from '../../opc/index';
import { openZip } from '../../opc/zip-limits';
import { peer, sync } from '../collab/test-support/peers';
import { sharedWorkbook } from '../collab/schema';
import { anchorToPixelBox, pixelBoxToAnchor } from '../layout/anchors';
import { objectGridMetrics } from '../layout/metrics';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { createEditSession } from './session';
import type { EditSession } from './types';

const previews = [1, 2, 3].map((shade) => encodePng(1, 1, Uint8Array.of(shade, 20, 30)));
const file = (sheet: string) => saveXlsx(createWorkbook({ sheets: [sheet] }));

function insert(session: EditSession, name: string, bytes: Uint8Array, x: number, y: number) {
	const sheet = session.workbook.sheets[0]!;
	return session.insertLocalObject(0, {
		kind: 'object',
		name,
		format: embeddableOfficePackageFormat('xlsx')!,
		bytes,
		preview: previews[sheet.drawings.length % 3]!,
		anchor: pixelBoxToAnchor(
			sheet,
			{ x, y, w: 90, h: 50 },
			objectGridMetrics(sheet),
			name === 'Two' ? 'twoCell' : 'oneCell',
		),
	});
}

/** Three files, each partly over the one before. */
async function three() {
	const session = createEditSession(createWorkbook({ sheets: ['From', 'To'] }));
	const files = await Promise.all(['A', 'B', 'C'].map(file));
	insert(session, 'One', files[0]!, 100, 60);
	insert(session, 'Two', files[1]!, 130, 30);
	insert(session, 'Three', files[2]!, 160, 90);
	return { session, book: session.workbook, files };
}

const names = (book: Workbook, sheet = 0) =>
	book.sheets[sheet]!.drawings.map((drawing) => 'name' in drawing && drawing.name);

function places(book: Workbook, sheet = 0) {
	const ws = book.sheets[sheet]!;
	return ws.drawings.map(({ anchor }) => anchorToPixelBox(ws, anchor, objectGridMetrics(ws)));
}

function fileOf(book: Workbook, index: number, sheet = 0) {
	const object = book.sheets[sheet]!.drawings[index];
	return object?.kind === 'embeddedObject' ? book.source?.parts.get(object.partName) : undefined;
}

it('cuts and pastes several files as one step each, in their places and order', async () => {
	const { session, book, files } = await three();
	const steps = () => {
		let count = 0;
		while (session.undo()) count++;
		for (let i = 0; i < count; i++) session.redo();
		return count;
	};
	const before = steps();
	// The order they were selected in does not change how they lie over each other.
	const clip = session.cutEmbeddedObjects(0, [2, 0, 1]);
	expect(names(book)).toEqual([]);
	expect(steps()).toBe(before + 1);
	expect(session.pasteEmbeddedObjects(1, { row: 4, col: 2 }, clip)).toEqual([0, 1, 2]);
	expect(steps()).toBe(before + 2);
	expect(names(book, 1)).toEqual(['One', 'Two', 'Three']);
	const grid = objectGridMetrics(book.sheets[1]!);
	const [x, y] = [grid.colLeft(2), grid.rowTop(4)];
	expect(places(book, 1)).toEqual([
		{ x, y: y + 30, w: 90, h: 50 },
		{ x: x + 30, y, w: 90, h: 50 },
		{ x: x + 60, y: y + 60, w: 90, h: 50 },
	]);
	const saved = await loadXlsx(await saveXlsx(book));
	expect(saved.sheets[0]!.drawings).toHaveLength(0);
	expect([0, 1, 2].map((i) => fileOf(saved, i, 1))).toEqual(files);
	session.undo();
	expect(names(book, 1)).toEqual([]);
	session.undo();
	expect(names(book)).toEqual(['One', 'Two', 'Three']);
	expect([0, 1, 2].map((i) => fileOf(book, i))).toEqual(files);
});

it('puts a group of duplicates 12 points beside and below the group that is selected', async () => {
	const { session, book } = await three();
	const from = places(book);
	const clip = session.copyEmbeddedObjects(0, [1, 2]);
	expect(session.pasteEmbeddedObjects(0, { drawings: [1, 2] }, clip)).toEqual([3, 4]);
	expect(places(book).slice(3)).toEqual(
		from.slice(1).map((box) => ({ ...box, x: box.x + 16, y: box.y + 16 })),
	);
});

it('leaves the sheet alone if any of the drawings cannot be cut', async () => {
	const { session, book } = await three();
	const second = book.sheets[0]!.drawings[1]!;
	if (second.kind !== 'embeddedObject') throw new Error('No file');
	book.source!.parts.delete(second.previewPartName);
	expect(() => session.cutEmbeddedObjects(0, [0, 1])).toThrow('cannot be copied');
	expect(() => session.cutEmbeddedObjects(0, [0, 3])).toThrow(RangeError);
	expect(() => session.cutEmbeddedObjects(0, [-1])).toThrow(RangeError);
	expect(() => session.cutEmbeddedObjects(0, [])).toThrow(RangeError);
	expect(names(book)).toEqual(['One', 'Two', 'Three']);
});

it('pastes the preview as a picture, with its size and its alternative text', async () => {
	const { session, book } = await three();
	const source = book.sheets[0]!.drawings[1]!;
	if (source.kind !== 'embeddedObject') throw new Error('No file');
	source.properties = { altText: 'Sales & expenses' };
	const clip = session.copyEmbeddedObjects(0, [1]);
	session.pasteEmbeddedObjects(1, { row: 1, col: 1 }, clip, 'picture');
	const saved = await loadXlsx(await saveXlsx(book));
	const [picture] = saved.sheets[1]!.drawings;
	if (picture?.kind !== 'image') throw new Error('No picture');
	expect(picture).toMatchObject({ name: 'Two', description: 'Sales & expenses' });
	expect(places(saved, 1)[0]).toMatchObject({ w: 90, h: 50 });
	expect(saved.source?.parts.get(picture.partName)).toEqual(previews[1]);
});

describe('pasting in another workbook', () => {
	it('brings the files but nothing that belongs to the workbook they came from', async () => {
		const { session, book, files } = await three();
		const first = book.sheets[0]!.drawings[0]!;
		if (first.kind !== 'embeddedObject') throw new Error('No file');
		first.properties = { altText: 'Plan', print: '0', macro: '[0]!Auto_Open', 'x:y': '1' };
		first.localOnly = true;
		const clip = session.cutEmbeddedObjects(0, [0, 1]);
		const other = createEditSession(createWorkbook({ sheets: ['Other'] }));
		insert(other, 'Mine', files[2]!, 0, 0);
		expect(other.pasteEmbeddedObjects(0, { row: 9, col: 0 }, clip)).toEqual([1, 2]);
		const pasted = other.workbook.sheets[0]!.drawings[1]!;
		expect(pasted).toMatchObject({ name: 'One', properties: { altText: 'Plan', print: '0' } });
		expect(pasted).not.toHaveProperty('localOnly');
		expect(pasted).not.toHaveProperty('properties.macro');
		expect([0, 1, 2].map((i) => fileOf(other.workbook, i))).toEqual([files[2], files[0], files[1]]);
		const saved = await loadXlsx(await saveXlsx(other.workbook));
		expect([0, 1, 2].map((i) => fileOf(saved, i))).toEqual([files[2], files[0], files[1]]);
		// The cut is still a step of the first workbook alone.
		expect(names(book)).toEqual(['Three']);
		session.undo();
		expect(names(book)).toEqual(['One', 'Two', 'Three']);
		expect(names(other.workbook)).toEqual(['Mine', 'One', 'Two']);
	});

	it('takes no macros, no package of another kind and no damaged item, and keeps the copy', async () => {
		const { session, book, files } = await three();
		const zip = await openZip(files[0]!, { label: 'Embedding' });
		const macros = await zip
			.file('xl/vbaProject.bin', 'opaque')
			.generateAsync({ type: 'uint8array' });
		insert(session, 'Macros', macros, 0, 0);
		const [good] = session.copyEmbeddedObjects(0, [0]);
		const withMacros = session.copyEmbeddedObjects(0, [0, 3]);
		const other = createEditSession(createWorkbook());
		const at = { row: 0, col: 0 };
		const part = (partName: string) => ({ ...good!, object: { ...good!.object, partName } });
		const box = (change: object) => ({ ...good!, box: { ...good!.box, ...change } });
		for (const clip of [
			withMacros,
			[part('xl/embeddings/a.docx')],
			[part('../xl/workbook.xml')],
			[{ ...good!, bytes: Uint8Array.of(1, 2, 3) }],
			[{ ...good!, preview: new Uint8Array(0) }],
			[{ ...good!, object: { ...good!.object, previewContentType: 'image/svg+xml' } }],
			[{ ...good!, object: { ...good!.object, name: 'bad\u0001' } }],
			[box({ x: Number.NaN })],
			[box({ w: -1 })],
			[box({ h: 1e12 })],
		])
			expect(() => other.pasteEmbeddedObjects(0, at, clip)).toThrow('cannot be pasted');
		expect(() =>
			other.pasteEmbeddedObjects(
				0,
				at,
				Array.from({ length: 513 }, () => good!),
			),
		).toThrow('too large');
		const big = { ...good!, bytes: new Uint8Array(MAX_LOCAL_OBJECT_BYTES + 1) };
		expect(() => other.pasteEmbeddedObjects(0, at, [big])).toThrow('too large');
		expect(other.workbook.sheets[0]!.drawings).toEqual([]);
		expect(other.workbook.source?.parts.size ?? 0).toBe(0);
		expect(other.canUndo()).toBe(false);
		// The workbook that already holds the file can have another copy of it.
		session.pasteEmbeddedObjects(0, at, withMacros);
		expect(fileOf(book, 5)).toEqual(macros);
	});
});

it('decides again whether a pasted file can be shared, whatever the copied one was', async () => {
	const a = peer(createWorkbook(), undefined, 1);
	const bytes = await file('Kept here');
	insert(a.edit, 'Kept here', bytes, 0, 0);
	const local = a.edit.workbook.sheets[0]!.drawings[0]!;
	if (local.kind !== 'embeddedObject') throw new Error('No file');
	local.localOnly = true;
	const b = peer(createWorkbook(), a, 2);
	const [pasted] = a.edit.pasteEmbeddedObjects(
		0,
		{ row: 5, col: 5 },
		a.edit.copyEmbeddedObjects(0, [0]),
	);
	sync(a, b);
	expect(a.edit.workbook.sheets[0]!.drawings[pasted!]).not.toHaveProperty('localOnly');
	expect(fileOf(b.edit.workbook, b.edit.workbook.sheets[0]!.drawings.length - 1)).toEqual(bytes);
});

it('cuts for everyone in a room and never takes a file whose newer version is on its way', async () => {
	const a = peer(createWorkbook(), undefined, 1);
	const bytes = await file('Shared');
	insert(a.edit, 'Shared', bytes, 0, 0);
	const b = peer(createWorkbook(), a, 2);
	const clip = b.edit.cutEmbeddedObjects(0, [0]);
	sync(a, b);
	expect(names(a.edit.workbook)).toEqual([]);
	b.edit.pasteEmbeddedObjects(0, { row: 3, col: 3 }, clip);
	sync(a, b);
	expect(fileOf(a.edit.workbook, 0)).toEqual(bytes);
	b.room.undo();
	b.room.undo();
	sync(a, b);
	expect(names(a.edit.workbook)).toEqual(['Shared']);

	const { objects } = sharedWorkbook(a.doc).parts;
	const key = [...objects.keys()].find((id) => !/[@+]$/.test(id) && objects.has(`${id}+`))!;
	objects.set(key, { ...(objects.get(key) as object), file: 'f'.repeat(64) });
	sync(a, b);
	expect(() => b.edit.cutEmbeddedObjects(0, [0])).toThrow('latest shared file is unavailable');
	expect(names(b.edit.workbook)).toEqual(['Shared']);
});
