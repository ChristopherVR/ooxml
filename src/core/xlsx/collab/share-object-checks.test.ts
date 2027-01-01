import { describe, expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { officeObjectFormat } from '../../office-object/types';
import { openZip } from '../../opc/zip-limits';
import { createEditSession } from '../edit/session';
import { pictureAnchorAt } from '../layout/anchors';
import { loadXlsx } from '../read/index';
import { sharedObjectAccepted } from '../share/object-share';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { PictureBridge } from './cell-pictures';
import { sharedWorkbook } from './schema';
import { type Peer, peer, sync } from './test-support/peers';

const preview = encodePng(1, 1, Uint8Array.of(1, 2, 3));
const anchor = pictureAnchorAt({ row: 1, col: 1 }, 100, 60);
const moved = pictureAnchorAt({ row: 5, col: 3 }, 180, 120);
const drawings = (p: Peer) => p.edit.workbook.sheets[0]!.drawings;
const insert = (p: Peer, bytes: Uint8Array, png = preview) =>
	p.edit.insertLocalObject(0, {
		kind: 'object',
		name: 'one',
		format: officeObjectFormat('xlsx'),
		bytes,
		anchor,
		preview: png,
	});

async function room() {
	const a = peer(createWorkbook(), undefined, 1);
	const bytes = await saveXlsx(createWorkbook());
	insert(a, bytes);
	const b = peer(createWorkbook(), a, 2);
	const {
		media,
		parts: { objects },
	} = sharedWorkbook(a.doc);
	const key = [...objects.keys()].find((key) => !/[@+]$/.test(key))!;
	const entry = objects.get(key) as Record<string, string>;
	return { a, b, bytes, media, objects, key, entry };
}

async function delayed() {
	const existing = await room();
	const { a, b, media, key, objects, entry } = existing;
	const next = await saveXlsx(createWorkbook({ sheets: ['Later'] }));
	const file = new PictureBridge(a.edit.workbook, media, false).hashOfDocument(next);
	const waiting = { ...entry, file };
	objects.set(key, waiting);
	sync(a, b);
	const arrive = () => {
		media.set(`object:${file}`, next);
		sync(a, b);
	};
	return { ...existing, next, waiting, arrive };
}

const carried = (p: Peer, index = 0) => {
	const object = drawings(p)[index];
	return object?.kind === 'embeddedObject' && p.edit.workbook.source?.parts.get(object.partName);
};

it('preserves a move made while the replacement file is in transit', async () => {
	const { a, b, bytes, objects, key, next, waiting, arrive } = await delayed();
	b.edit.setDrawingAnchor(0, 0, moved);
	sync(a, b);
	expect(objects.get(key)).toEqual(waiting);
	expect(drawings(a)[0]?.anchor).toEqual(moved);
	expect(carried(a)).toEqual(bytes);
	a.edit.setComment(0, { row: 1, col: 2 }, 'Keep the move', 'Ann');
	sync(a, b);
	arrive();
	for (const p of [a, b, peer(createWorkbook(), a, 3)]) {
		expect(drawings(p)).toHaveLength(1);
		expect(drawings(p)[0]?.anchor).toEqual(moved);
		expect(carried(p)).toEqual(next);
	}
	expect(b.room.undo()).toBe(true);
	sync(a, b);
	expect(drawings(a)[0]?.anchor).toEqual(anchor);
	expect(carried(a)).toEqual(next);
});

it('keeps a pending file deleted on arrival and restores its latest bytes on undo', async () => {
	const { a, b, objects, arrive, next } = await delayed();
	b.edit.deleteDrawing(0, 0);
	sync(a, b);
	expect(objects.size).toBe(0);
	arrive();
	for (const p of [a, b, peer(createWorkbook(), b, 3)]) expect(drawings(p)).toHaveLength(0);
	expect(b.room.undo()).toBe(true);
	sync(a, b);
	for (const p of [a, b]) expect(carried(p)).toEqual(next);
	expect(b.room.redo()).toBe(true);
	sync(a, b);
	expect(drawings(a)).toHaveLength(0);
});

it('refuses a stale file edit until the pending attachment arrives, without minting another key', async () => {
	const { a, b, objects, bytes, arrive, next } = await delayed();
	const update = { bytes: await saveXlsx(createWorkbook({ sheets: ['New'] })), preview };
	const before = b.edit.workbook.source?.parts.size;
	expect(() => b.edit.replaceEmbeddedObject(0, 0, update)).toThrow(
		'latest shared file is unavailable',
	);
	expect(b.edit.workbook.source?.parts.size).toBe(before);
	expect(carried(b)).toEqual(bytes);
	expect(b.room.canUndo()).toBe(false);
	expect(objects.size).toBe(3);
	arrive();
	expect(carried(b)).toEqual(next);
	b.edit.replaceEmbeddedObject(0, 0, update);
	sync(a, b);
	expect(objects.size).toBe(3);
	for (const p of [a, b, peer(createWorkbook(), a, 3)]) {
		expect(drawings(p)).toHaveLength(1);
		expect(carried(p)).toEqual(update.bytes);
		expect(p.errors).toEqual([]);
	}
});

it('undoes a delete before a late preview arrives and keeps a second file independent', async () => {
	const { a, b, media, objects, entry, key, bytes } = await room();
	const newer = encodePng(1, 1, Uint8Array.of(4, 5, 6));
	const staging = createWorkbook();
	staging.source = { parts: new Map([['xl/media/new.png', newer]]) };
	const hash = new PictureBridge(staging, media, false).hashOfPart(
		'xl/media/new.png',
		'image/png',
	)!;
	objects.set(key, { ...entry, preview: hash });
	sync(a, b);
	const second = await saveXlsx(createWorkbook({ sheets: ['Other'] }));
	insert(b, second);
	b.edit.deleteDrawing(0, 0);
	sync(a, b);
	expect(carried(a)).toEqual(second);
	expect(b.room.undo()).toBe(true);
	sync(a, b);
	for (const p of [a, b]) {
		expect(drawings(p)).toHaveLength(2);
		expect(carried(p)).toEqual(bytes);
		expect(carried(p, 1)).toEqual(second);
	}
	expect(() => b.edit.replaceEmbeddedObject(0, 0, { bytes, preview })).toThrow('Save a copy');
	b.edit.setDrawingAnchor(0, 1, moved);
	sync(a, b);
	media.set(hash, { t: 'image/png', b: newer });
	sync(a, b);
	for (const p of [a, b, peer(createWorkbook(), b, 3)]) {
		const book = await loadXlsx(await saveXlsx(p.edit.workbook));
		const [first, other] = book.sheets[0]!.drawings;
		expect(
			first?.kind === 'embeddedObject' && book.source?.parts.get(first.previewPartName),
		).toEqual(newer);
		expect(other?.anchor).toEqual(moved);
		expect(other?.kind === 'embeddedObject' && book.source?.parts.get(other.partName)).toEqual(
			second,
		);
	}
});

/** A file with distinct parts containing the same document, as repeated pastes produce. */
function copies(bytes: Uint8Array, count: number) {
	const book = createWorkbook();
	createEditSession(book).insertLocalObject(0, {
		kind: 'object',
		name: 'copy',
		format: officeObjectFormat('xlsx'),
		bytes,
		anchor,
		preview,
	});
	const sheet = book.sheets[0]!;
	const first = sheet.drawings[0];
	if (first?.kind !== 'embeddedObject') throw new Error('Missing embedded document');
	for (let n = 2; n <= count; n++) {
		const partName = `xl/embeddings/oleObject${n}.xlsx`;
		book.source!.parts.set(partName, bytes);
		sheet.drawings.push({ ...first, name: `copy ${n}`, partName });
	}
	return book;
}

it.each([1, 2])(
	'reconciles two inserts for the last slot when editor %i frees capacity',
	async (who) => {
		const bytes = await saveXlsx(createWorkbook());
		const a = peer(copies(bytes, 511), undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		const one = await saveXlsx(createWorkbook({ sheets: ['First'] }));
		const two = await saveXlsx(createWorkbook({ sheets: ['Second'] }));
		insert(a, one);
		insert(b, two);
		sync(a, b);
		const c = peer(createWorkbook(), a, 3);
		a.edit.setDrawingAnchor(0, 1, moved);
		sync(a, b, c);
		expect(drawings(b).at(-1)).not.toHaveProperty('localOnly');
		expect(() => b.edit.replaceEmbeddedObject(0, 512, { bytes, preview })).toThrow('Save a copy');
		(who === 1 ? a : b).edit.deleteDrawing(0, 0);
		sync(a, b, c);
		for (const p of [a, b, c]) {
			expect(drawings(p)).toHaveLength(512);
			expect(carried(p, 510)).toEqual(one);
			expect(carried(p, 511)).toEqual(two);
			expect(drawings(p)[0]?.anchor).toEqual(moved);
			expect(drawings(p).at(-1)).not.toHaveProperty('localOnly');
			expect(p.errors).toEqual([]);
		}
		b.edit.replaceEmbeddedObject(0, 511, { bytes, preview });
		sync(a, b, c);
		for (const p of [a, b, c]) {
			expect(drawings(p)).toHaveLength(512);
			expect(carried(p, 511)).toEqual(bytes);
		}
	},
);

it.each([
	{ connected: true, copy: false },
	{ connected: false, copy: false },
	{ connected: true, copy: true },
])(
	'keeps a 513th object local when a collaborator frees a slot (connected $connected, paste $copy)',
	async ({ connected, copy }) => {
		const bytes = await saveXlsx(createWorkbook());
		const a = peer(copies(bytes, 512), undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		const { media, parts } = sharedWorkbook(a.doc);
		const extra = await saveXlsx(createWorkbook({ sheets: ['Private'] }));
		if (!connected) a.gate(false);
		if (copy) a.edit.copyEmbeddedObject(0, 0)(0, { drawing: 0 });
		else insert(a, extra);
		const item = drawings(a).at(-1);
		if (item?.kind !== 'embeddedObject') throw new Error('Missing local document');
		expect(sharedObjectAccepted(a.edit.workbook, item)).toBe(false);
		if (!connected) a.gate(true);
		expect(media.size).toBe(2);
		expect(parts.objects.size).toBe(3 * 512);
		sync(a, b);
		b.edit.deleteDrawing(0, 0);
		sync(a, b);
		expect(drawings(a)).toContain(item);
		expect(drawings(a)).toHaveLength(512);
		a.edit.setDrawingAnchor(0, drawings(a).indexOf(item), moved);
		a.edit.replaceEmbeddedObject(0, drawings(a).indexOf(item), {
			bytes: await saveXlsx(createWorkbook({ sheets: ['Edited locally'] })),
			preview,
		});
		sync(a, b);
		expect(drawings(b)).toHaveLength(511);
		expect(drawings(a).at(-1)).toMatchObject({ localOnly: true, anchor: moved });
		expect(media.size).toBe(2);
		expect([...a.leftOut, ...b.leftOut]).toEqual([]);
	},
);

it('holds back extra objects already present on opening a shared file', async () => {
	const book = copies(await saveXlsx(createWorkbook()), 513);
	const a = peer(book);
	const b = peer(createWorkbook(), a);
	expect(drawings(a)).toHaveLength(513);
	expect(drawings(b)).toHaveLength(512);
	expect(drawings(a).at(-1)).toMatchObject({ name: 'copy 513', localOnly: true });
	expect(sharedWorkbook(a.doc).parts.objects.size).toBe(3 * 512);
	a.edit.deleteDrawing(0, 0);
	sync(a, b);
	expect(drawings(a)).toHaveLength(512);
	expect(drawings(b)).toHaveLength(511);
	expect([...a.errors, ...b.errors, ...a.leftOut, ...b.leftOut]).toEqual([]);
});

async function paddedWorkbook(size: number) {
	const zip = await openZip(await saveXlsx(createWorkbook()), { label: 'Attachment' });
	return zip.file('xl/data.bin', new Uint8Array(size)).generateAsync({ type: 'uint8array' });
}

it('applies a concurrently added file after a smaller replacement frees enough bytes', async () => {
	const a = peer(copies(await paddedWorkbook(1024 * 1024), 31), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	insert(a, await paddedWorkbook(448 * 1024));
	const second = await paddedWorkbook(512 * 1024);
	insert(b, second);
	for (const p of [a, b]) expect(sharedWorkbook(p.doc).parts.objects.size).toBe(3 * 32);
	sync(a, b);
	expect(drawings(a)).toHaveLength(32);
	const small = await saveXlsx(createWorkbook());
	a.edit.replaceEmbeddedObject(0, 0, { bytes: small, preview });
	sync(a, b);
	for (const p of [a, b]) {
		expect(drawings(p)).toHaveLength(33);
		expect(carried(p)).toEqual(small);
		expect(carried(p, 32)).toHaveLength(second.length);
		expect(p.errors).toEqual([]);
	}
});

it('rejects an edit that would push an existing file past the shared sheet limit', async () => {
	const small = await paddedWorkbook(1024 * 1024);
	const large = await paddedWorkbook(3 * 1024 * 1024);
	const a = peer(copies(small, 31));
	const count = sharedWorkbook(a.doc).media.size;
	insert(a, large);
	expect(drawings(a).at(-1)).toMatchObject({ localOnly: true });
	expect(() => a.edit.replaceEmbeddedObject(0, 0, { bytes: large, preview })).toThrow(
		'cannot be shared',
	);
	expect(sharedWorkbook(a.doc).media.size).toBe(count);
	expect(drawings(a)[0]).toMatchObject({ partName: 'xl/embeddings/oleObject1.xlsx' });
	expect(drawings(a)[30]).toMatchObject({ name: 'copy 31' });
	expect(sharedWorkbook(a.doc).parts.objects.size).toBe(3 * 31);
});

describe('data an embedded document can carry', () => {
	it('leaves another local package and its preview intact when a peer adds and removes a file', async () => {
		const seed = peer(createWorkbook());
		const opaque = Uint8Array.of(4, 3, 2, 1);
		insert(seed, opaque);
		const opened = await loadXlsx(await saveXlsx(seed.edit.workbook));
		const a = peer(createWorkbook(), undefined, 1);
		const b = peer(opened, a, 2);
		const bytes = await saveXlsx(createWorkbook());
		insert(a, bytes);
		sync(a, b);
		const files = async () => {
			const book = await loadXlsx(await saveXlsx(b.edit.workbook));
			return book.sheets[0]!.drawings.map(
				(object) =>
					object.kind === 'embeddedObject' && [
						book.source?.parts.get(object.partName),
						book.source?.parts.get(object.previewPartName),
					],
			);
		};
		expect(await files()).toEqual([
			[opaque, preview],
			[bytes, preview],
		]);
		expect(drawings(a)).toHaveLength(1);
		a.edit.deleteDrawing(0, 0);
		sync(a, b);
		expect(await files()).toEqual([[opaque, preview]]);
		expect(b.errors).toEqual([]);
	});

	it('bounds the number of copies a single package reference can create', async () => {
		const { a, b, objects, key, entry } = await room();
		const prefix = key.split('/')[0];
		a.doc.transact(() => {
			for (let i = 1; i <= 512; i++) {
				const id = `${prefix}/copy-${i}`;
				objects.set(id, entry);
				objects.set(id + '@', { i, a: anchor });
				objects.set(id + '+', true);
			}
		});
		sync(a, b);
		expect(drawings(b)).toHaveLength(512);
		expect(b.leftOut).toContain('objects.entry');
		expect(b.errors).toEqual([]);
	});

	it('does not send a file or a preview if either one is unavailable or unsupported', async () => {
		const a = peer(createWorkbook());
		const b = peer(createWorkbook(), a);
		const bytes = await saveXlsx(createWorkbook());
		const large = new Uint8Array(16 * 1024 * 1024 + 1);
		insert(a, large);
		insert(a, bytes, Uint8Array.of(1));
		insert(a, Uint8Array.of(0, 1, 2));
		expect(drawings(a)).toHaveLength(3);
		sync(a, b);
		expect(drawings(b)).toHaveLength(0);
		expect(sharedWorkbook(a.doc).media.size).toBe(0);
		b.edit.setComment(0, { row: 1, col: 1 }, 'Hello', 'Ann');
		sync(a, b);
		expect(drawings(a)).toHaveLength(3);
	});

	it('refuses a change that would remove a shared document for everyone else', async () => {
		const { a, b, bytes } = await room();
		expect(() => a.edit.replaceEmbeddedObject(0, 0, { bytes, preview: new Uint8Array(0) })).toThrow(
			'cannot be shared',
		);
		sync(a, b);
		expect(drawings(a)).toEqual(drawings(b));
		expect(drawings(a)).toHaveLength(1);
	});

	it('applies an icon or content display change without replacing the attached file', async () => {
		const { a, b, objects, key, entry, bytes } = await room();
		for (const showContent of [true, undefined]) {
			objects.set(key, showContent ? { ...entry, showContent } : entry);
			sync(a, b);
			const book = await loadXlsx(await saveXlsx(b.edit.workbook));
			const object = book.sheets[0]!.drawings[0];
			if (object?.kind !== 'embeddedObject') throw new Error('Missing embedded document');
			expect(object.showContent).toBe(showContent);
			expect(book.source?.parts.get(object.partName)).toEqual(bytes);
			expect(book.source?.parts.get(object.previewPartName)).toEqual(preview);
		}
	});

	it('refuses malformed metadata, a foreign path, a link, a macro, or unverified bytes', async () => {
		const { a, b, media, objects, key, entry } = await room();
		const prefix = key.split('/')[0];
		const bridge = new PictureBridge(a.edit.workbook, media, true);
		const fake = bridge.hashOfDocument(Uint8Array.of(1, 2, 3));
		media.set(`object:${'1'.repeat(64)}`, media.get(`object:${entry.file}`));
		const changes = [
			{ progId: 'Package' },
			{ extension: 'docm' },
			{ sourceXml: '<x/>' },
			{ partName: '../xl/workbook.xml' },
			{ contentType: 'text/html' },
			{ properties: { macro: 'Auto_Open' } },
			{ properties: { print: 'yes' } },
			{ link: 'https://example.org' },
			{ autoLoad: true },
			{ name: 'bad\u0001' },
			{ showContent: 'true' },
			{ file: '1'.repeat(64) },
			{ file: fake },
			{ file: entry.preview },
			{ preview: entry.file },
			{ preview: '\\file' },
		];
		a.doc.transact(() => {
			for (const [i, change] of changes.entries()) {
				const id = `${prefix}/invalid-${i}`;
				objects.set(id, { ...entry, ...change });
				objects.set(id + '@', { i, a: anchor });
				objects.set(id + '+', true);
			}
			const id = `${prefix}/invalid-anchor`;
			objects.set(id, entry);
			objects.set(id + '+', true);
			objects.set(id + '@', { i: 88, a: { ...anchor, from: { ...anchor.from, row: 1_048_576 } } });
		});
		sync(a, b);
		expect(drawings(b)).toHaveLength(1);
		expect(b.leftOut).toContain('objects.entry');
		b.edit.setDrawingAnchor(0, 0, moved);
		expect(sharedWorkbook(b.doc).parts.objects.size).toBe(objects.size);
		expect([...a.errors, ...b.errors]).toEqual([]);
	});

	it('retains a valid object while a new package is missing, then applies its bytes', async () => {
		const { a, b, bytes, next, waiting, key, arrive } = await delayed();
		expect(carried(b)).toEqual(bytes);
		b.edit.setComment(0, { row: 1, col: 2 }, 'Keep the new object', 'Ann');
		expect(sharedWorkbook(b.doc).parts.objects.get(key)).toEqual(waiting);
		a.edit.setCellValue(0, 2, 0, 7);
		sync(a, b);
		arrive();
		expect(carried(b)).toEqual(next);
		expect(b.errors).toEqual([]);
	});

	it.each(['macro', 'project', 'control', 'wrong kind', 'external main'])(
		'keeps a package with a %s local even if it claims to be XLSX',
		async (issue) => {
			const bytes = await saveXlsx(createWorkbook());
			const zip = await openZip(bytes, { label: 'Embedding' });
			const types = '[Content_Types].xml';
			const root = '_rels/.rels';
			const change = async (name: string, from: string, to: string) => {
				zip.file(name, (await zip.file(name)!.async('string')).replace(from, to));
			};
			if (issue === 'project') zip.file('xl/vbaProject.bin', 'opaque');
			if (issue === 'macro')
				await change(
					'xl/_rels/workbook.xml.rels',
					'relationships/styles',
					'relationships/vbaProject',
				);
			if (issue === 'control')
				await change(
					types,
					'</Types>',
					'<Override PartName="/xl/x.bin" ContentType="application/vnd.ms-office.activeX"/></Types>',
				);
			if (issue === 'wrong kind')
				await change(types, 'spreadsheetml.sheet.main', 'wordprocessingml.document.main');
			if (issue === 'external main')
				await change(
					root,
					'Target="xl/workbook.xml"',
					'Target="xl/workbook.xml" TargetMode="External"',
				);
			const bad = await zip.generateAsync({ type: 'uint8array' });
			const a = peer(createWorkbook());
			insert(a, bad);
			const b = peer(createWorkbook(), a);
			expect(drawings(b)).toHaveLength(0);
			expect(sharedWorkbook(a.doc).media.size).toBe(0);
			const saved = await loadXlsx(await saveXlsx(a.edit.workbook));
			const object = saved.sheets[0]!.drawings[0];
			expect(object).not.toHaveProperty('localOnly');
			expect(object?.kind === 'embeddedObject' && saved.source?.parts.get(object.partName)).toEqual(
				bad,
			);
		},
	);
});
