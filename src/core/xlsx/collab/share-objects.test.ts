import { describe, expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import {
	createOfficeObject,
	OFFICE_OBJECT_KINDS,
	officeObjectFormat,
} from '../../office-object/index';
import { createEditSession } from '../edit/session';
import { pictureAnchorAt } from '../layout/anchors';
import type { EmbeddedDocumentObject, Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { readSharedWorkbook } from './adapter';
import { sharedWorkbook } from './schema';
import { type Peer, peer, sync } from './test-support/peers';

const preview = encodePng(2, 1, Uint8Array.of(200, 50, 50, 50, 50, 200));
const updated = encodePng(1, 2, Uint8Array.of(10, 20, 30, 40, 50, 60));
const anchor = pictureAnchorAt({ row: 2, col: 3 }, 180, 120);
const moved = pictureAnchorAt({ row: 8, col: 6 }, 280, 160);
const file = (sheet = 'Embedded') => saveXlsx(createWorkbook({ sheets: [sheet] }));
const reopen = async (p: Peer) => loadXlsx(await saveXlsx(p.edit.workbook));
const drawn = (book: Workbook, sheet = 0) =>
	book.sheets[sheet]!.drawings.filter(
		(d): d is EmbeddedDocumentObject => d.kind === 'embeddedObject',
	);
const objects = (p: Peer) => drawn(p.edit.workbook);
const payload = (book: Workbook, n = 0, sheet = 0) => {
	const object = drawn(book, sheet)[n]!;
	return {
		bytes: book.source?.parts.get(object.partName),
		preview: book.source?.parts.get(object.previewPartName),
		anchor: object.anchor,
	};
};

function insert(p: Peer, bytes: Uint8Array, showContent = true, place = anchor) {
	return p.edit.insertLocalObject(0, {
		kind: 'object',
		name: 'Example.xlsx',
		bytes,
		format: officeObjectFormat('xlsx'),
		anchor: place,
		preview,
		showContent,
	});
}

it.each(OFFICE_OBJECT_KINDS)('shares the %s file created by Insert Object', async (kind) => {
	const a = peer(createWorkbook());
	const bytes = await createOfficeObject(kind);
	const format = officeObjectFormat(kind);
	a.edit.insertLocalObject(0, {
		kind: 'object',
		name: 'Document',
		format,
		bytes,
		preview,
		anchor,
	});
	const b = peer(createWorkbook(), a);
	expect(objects(b)[0]).toMatchObject({ contentType: format.mime, progId: format.progId });
	expect(payload(await reopen(b))).toEqual({ bytes, preview, anchor });
});

it('retains local markup and unknown properties through a peer move and undo of a delete', async () => {
	const seed = peer(createWorkbook());
	insert(seed, await file());
	const opened = await reopen(seed);
	const original = drawn(opened)[0]!;
	original.properties = { altText: 'One & two', print: '0', macro: 'NeverSend' };
	const a = peer(opened, undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	expect(objects(b)[0]?.properties).toEqual({ altText: 'One & two', print: '0' });
	expect(JSON.stringify([...sharedWorkbook(a.doc).parts.objects.values()])).not.toContain(
		'NeverSend',
	);
	b.edit.setDrawingAnchor(0, 0, moved);
	sync(a, b);
	b.edit.deleteDrawing(0, 0);
	sync(a, b);
	b.room.undo();
	sync(a, b);
	expect(objects(a)[0]).toMatchObject({ ...original, anchor: moved });
	expect(drawn(await reopen(a))[0]?.properties).toEqual(original.properties);
	expect(drawn(await reopen(b))[0]?.properties).toEqual({ altText: 'One & two', print: '0' });
});

it('adds the objects of an older room once and leaves a read-only participant’s file intact', async () => {
	const old = peer(createWorkbook(), undefined, 9);
	old.room.dispose();
	sharedWorkbook(old.doc).meta.delete('objects');
	const seed = createWorkbook();
	createEditSession(seed).insertLocalObject(0, {
		kind: 'object',
		name: 'Existing',
		format: officeObjectFormat('xlsx'),
		bytes: await file(),
		preview,
		anchor,
	});
	const bytes = await saveXlsx(seed);
	const viewer = peer(await loadXlsx(bytes), old, 3, false);
	expect(objects(viewer)).toHaveLength(1);
	expect(sharedWorkbook(viewer.doc).meta.has('objects')).toBe(false);
	const a = peer(await loadXlsx(bytes), old, 1);
	const b = peer(await loadXlsx(bytes), old, 2);
	sync(a, b, viewer);
	viewer.gate(true);
	sync(a, b, viewer);
	for (const p of [a, b, viewer, peer(createWorkbook(), a, 7)]) {
		expect(objects(p)).toHaveLength(1);
		expect(p.room.canUndo()).toBe(false);
		expect([...p.errors, ...p.leftOut]).toEqual([]);
	}
});

it('gives a collaborator the inserted document and its preview, also after saving', async () => {
	const a = peer(createWorkbook(), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	const bytes = await file();
	insert(a, bytes);
	sync(a, b);
	for (const book of [b.edit.workbook, await reopen(b), readSharedWorkbook(b.doc)]) {
		const object = book.sheets[0]?.drawings[0];
		expect(object).toMatchObject({
			kind: 'embeddedObject',
			name: 'Example.xlsx',
			anchor,
			showContent: true,
		});
		expect(payload(book)).toEqual({ bytes, preview, anchor });
	}
	expect(b.room.canUndo()).toBe(false);
	expect(a.room.undo()).toBe(true);
	sync(a, b);
	expect(objects(b)).toHaveLength(0);
	expect(a.room.redo()).toBe(true);
	sync(a, b);
	expect(payload(b.edit.workbook)).toEqual({ bytes, preview, anchor });
	expect([...a.errors, ...b.errors, ...b.leftOut]).toEqual([]);
});

it('keeps independent packages when two people add the same icon with the same name', async () => {
	const a = peer(createWorkbook(), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	const bytes = await file();
	insert(a, bytes, false);
	insert(b, bytes, false);
	sync(a, b);
	const c = peer(createWorkbook(), b, 3);
	expect(sharedWorkbook(a.doc).media.size).toBe(2);
	for (const p of [a, b, c]) {
		expect(objects(p)).toHaveLength(2);
		expect(new Set(objects(p).map((d) => d.partName)).size).toBe(2);
		expect(objects(p).every((d) => d.showContent === undefined)).toBe(true);
	}
	const one = await file('First');
	const two = await file('Second');
	a.edit.replaceEmbeddedObject(0, 0, { bytes: one, preview });
	b.edit.replaceEmbeddedObject(0, 1, { bytes: two, preview: updated });
	sync(a, b, c);
	for (const p of [a, b, c]) {
		const book = await reopen(p);
		expect(payload(book)).toEqual({ bytes: one, preview, anchor });
		expect(payload(book, 1)).toEqual({ bytes: two, preview: updated, anchor });
		expect(drawn(book).every((d) => !d.showContent)).toBe(true);
	}
});

it('keeps three copies distinct when a late arrival moves the second during another edit', async () => {
	const a = peer(createWorkbook(), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	const bytes = await file();
	const third = pictureAnchorAt({ row: 17, col: 2 }, 180, 120);
	for (const at of [anchor, moved, third]) insert(a, bytes, true, at);
	sync(a, b);
	const c = peer(createWorkbook(), b, 3);
	const before = objects(c).map((object) => object.partName);
	expect(new Set(before).size).toBe(3);
	const localPreviews = objects(a).map((object) => object.previewPartName);
	expect(new Set(localPreviews).size).toBe(3);
	const newPlace = pictureAnchorAt({ row: 12, col: 0 }, 144, 144);
	const edited = await file('Edited');
	c.edit.setDrawingAnchor(0, 1, newPlace);
	a.edit.replaceEmbeddedObject(0, 1, { bytes: edited, preview: updated });
	b.edit.deleteDrawing(0, 2);
	sync(a, b, c);
	for (const p of [a, b, c]) {
		const book = await reopen(p);
		expect(drawn(book)).toHaveLength(2);
		expect(payload(book)).toEqual({ bytes, preview, anchor });
		expect(payload(book, 1)).toEqual({ bytes: edited, preview: updated, anchor: newPlace });
	}
	b.room.undo();
	c.room.undo();
	sync(a, b, c);
	for (const p of [a, b, c]) {
		expect(objects(p).map((o) => o.anchor)).toEqual([anchor, moved, third]);
		expect(payload(p.edit.workbook, 1).bytes).toEqual(edited);
		expect(payload(p.edit.workbook, 2).bytes).toEqual(bytes);
		expect([...p.leftOut, ...p.errors]).toEqual([]);
	}
});

describe.each([
	[1, 2],
	[2, 1],
])('two authors (%i and %i)', (first, second) => {
	it('merges a move with a content edit and undoes just the edit, including the preview', async () => {
		const a = peer(createWorkbook(), undefined, first);
		const before = await file();
		insert(a, before);
		const b = peer(createWorkbook(), a, second);
		const after = await file('After');
		const name = objects(b)[0]!.partName;
		a.edit.replaceEmbeddedObject(0, 0, { bytes: after, preview: updated });
		b.edit.setDrawingAnchor(0, 0, moved);
		sync(a, b);
		const next = { bytes: after, preview: updated, anchor: moved };
		for (const p of [a, b]) expect(payload(p.edit.workbook)).toEqual(next);
		const changed = objects(b)[0]!.partName;
		expect(changed).not.toBe(name);
		expect(a.room.undo()).toBe(true);
		sync(a, b);
		expect(payload(await reopen(b))).toEqual({ bytes: before, preview, anchor: moved });
		expect(objects(b)[0]!.partName).toBe(name);
		expect(a.room.redo()).toBe(true);
		sync(a, b);
		expect(objects(b)[0]!.partName).toBe(changed);
		const late = peer(createWorkbook(), b, 8, false);
		expect(payload(await reopen(late))).toEqual(next);
		b.edit.deleteDrawing(0, 0);
		sync(a, b, late);
		expect(drawn(await reopen(late))).toHaveLength(0);
		expect(b.room.undo()).toBe(true);
		sync(a, b, late);
		expect(payload(await reopen(a))).toEqual(next);
		expect(b.room.redo()).toBe(true);
		sync(a, b, late);
		for (const p of [a, b, late]) {
			expect(objects(p)).toEqual([]);
			expect([...p.errors, ...p.leftOut]).toEqual([]);
		}
	});

	it('takes one complete version of the same document, then lets a delete win over an edit', async () => {
		const a = peer(createWorkbook(), undefined, first);
		insert(a, await file());
		const b = peer(createWorkbook(), a, second);
		const one = { bytes: await file('First'), preview };
		const two = { bytes: await file('Second'), preview: updated };
		a.edit.replaceEmbeddedObject(0, 0, one);
		b.edit.replaceEmbeddedObject(0, 0, two);
		sync(a, b);
		for (const p of [a, b])
			expect(payload(p.edit.workbook)).toEqual({ ...(first > second ? one : two), anchor });
		const last = { bytes: await file('Last'), preview, anchor: moved };
		b.edit.deleteDrawing(0, 0);
		a.edit.replaceEmbeddedObject(0, 0, last);
		sync(a, b);
		for (const p of [a, b]) expect(objects(p)).toEqual([]);
		b.room.undo();
		sync(a, b);
		for (const p of [a, b]) expect(payload(p.edit.workbook)).toEqual(last);
	});
});
