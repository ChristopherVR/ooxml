import { describe, expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { officeObjectFormat } from '../../office-object/types';
import { openZip } from '../../opc/zip-limits';
import { pictureAnchorAt } from '../layout/anchors';
import { loadXlsx } from '../read/index';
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
		const { a, b, bytes, media, objects, key, entry } = await room();
		const next = await saveXlsx(createWorkbook({ sheets: ['Later'] }));
		const bridge = new PictureBridge(a.edit.workbook, media, false);
		const file = bridge.hashOfDocument(next);
		objects.set(key, { ...entry, file });
		sync(a, b);
		const carried = () => {
			const object = drawings(b)[0];
			return (
				object?.kind === 'embeddedObject' && b.edit.workbook.source?.parts.get(object.partName)
			);
		};
		expect(carried()).toEqual(bytes);
		b.edit.setComment(0, { row: 1, col: 2 }, 'Keep the new object', 'Ann');
		expect(sharedWorkbook(b.doc).parts.objects.get(key)).toEqual({ ...entry, file });
		a.edit.setCellValue(0, 2, 0, 7);
		sync(a, b);
		media.set(`object:${file}`, next);
		sync(a, b);
		expect(carried()).toEqual(next);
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
			expect(object?.kind === 'embeddedObject' && saved.source?.parts.get(object.partName)).toEqual(
				bad,
			);
		},
	);
});
