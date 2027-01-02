import { createHash } from 'node:crypto';
import { beforeAll, expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { officeObjectFormat } from '../../office-object/index';
import { pictureAnchorAt } from '../layout/anchors';
import type { Model3DObject, Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { sharedObjectAccepted } from '../share/asset-limit';
import { loadSharedDrawings } from '../share/late';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { sharedWorkbook } from './schema';
import { type Peer, peer, sync } from './test-support/peers';

beforeAll(loadSharedDrawings);

const preview = encodePng(2, 1, Uint8Array.of(200, 50, 50, 50, 50, 200));
const anchor = pictureAnchorAt({ row: 2, col: 3 }, 180, 120);
const moved = pictureAnchorAt({ row: 8, col: 6 }, 280, 160);
const MiB = 1024 * 1024;

/** A GLB with nothing but its JSON, filled up with `pad` spaces. */
function glb(extra: object = {}, pad = 0): Uint8Array {
	const text = JSON.stringify({ asset: { version: '2.0' }, ...extra });
	const json = new TextEncoder().encode(text + ' '.repeat(((4 - (text.length % 4)) % 4) + pad));
	const data = new Uint8Array(20 + json.length);
	const view = new DataView(data.buffer);
	[0x46546c67, 2, data.length, json.length, 0x4e4f534a].forEach((word, n) =>
		view.setUint32(n * 4, word, true),
	);
	data.set(json, 20);
	return data;
}

const insert = (p: Peer, bytes = glb(), name = 'Chair') =>
	p.edit.insertLocalObject(0, {
		kind: 'model3d',
		name,
		bytes,
		preview,
		anchor,
		metersPerModelUnit: 20,
	});
const modelsIn = (book: Workbook) =>
	book.sheets[0]!.drawings.filter((d): d is Model3DObject => d.kind === 'model3d');
const models = (p: Peer) => modelsIn(p.edit.workbook);
const names = (p: Peer) => models(p).map(({ name }) => name);
const reopen = async (p: Peer) => loadXlsx(await saveXlsx(p.edit.workbook));

it('gives a collaborator a 3D model that their file opens with again', async () => {
	const a = peer(createWorkbook(), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	insert(a);
	sync(a, b);
	for (const book of [b.edit.workbook, await reopen(b)]) {
		const [model] = modelsIn(book);
		expect(model).toMatchObject({ name: 'Chair', anchor, metersPerModelUnit: 20 });
		expect(book.source?.parts.get(model!.partName)).toEqual(glb());
		expect(book.source?.parts.get(model!.previewPartName)).toEqual(preview);
	}
	b.edit.setDrawingAnchor(0, 0, moved);
	sync(a, b);
	expect(models(a)[0]?.anchor).toEqual(moved);
	b.edit.deleteDrawing(0, 0);
	sync(a, b);
	expect(models(a)).toHaveLength(0);
	b.room.undo();
	sync(a, b);
	for (const p of [a, b]) {
		expect(models(p)[0]?.anchor).toEqual(moved);
		expect([...p.errors, ...p.leftOut]).toEqual([]);
	}
});

it('leaves the scene of an opened model in place when a collaborator moves it', async () => {
	const seed = peer(createWorkbook());
	insert(seed);
	const a = peer(await reopen(seed), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	const { sourceXml } = models(a)[0]!;
	expect(sourceXml).toContain('am3d:camera');
	b.edit.setDrawingAnchor(0, 0, moved);
	sync(a, b);
	expect(models(a)[0]).toMatchObject({ anchor: moved, sourceXml });
	expect(models(b)[0]).not.toHaveProperty('sourceXml');
});

it('counts embedded documents and 3D models in one limit per sheet', async () => {
	const a = peer(createWorkbook(), undefined, 1);
	const large = glb({}, 12 * MiB);
	for (const name of ['One', 'Two', 'Three']) insert(a, large, name);
	expect(models(a).map((d) => d.localOnly)).toEqual([undefined, undefined, true]);
	expect(sharedObjectAccepted(a.edit.workbook, models(a)[2]!)).toBe(false);
	const b = peer(createWorkbook(), a, 2);
	expect(names(b)).toEqual(['One', 'Two']);
	a.edit.insertLocalObject(0, {
		kind: 'object',
		name: 'Book',
		format: officeObjectFormat('xlsx'),
		bytes: await saveXlsx(createWorkbook()),
		preview,
		anchor,
	});
	sync(a, b);
	expect(b.edit.workbook.sheets[0]!.drawings.map((d) => d.kind)).toEqual([
		'model3d',
		'model3d',
		'embeddedObject',
	]);
	expect([...a.errors, ...b.errors, ...b.leftOut]).toEqual([]);
});

it('shows a model that was only here once, when space for its entry comes free', async () => {
	const seed = peer(createWorkbook());
	const large = glb({}, 12 * MiB);
	for (const name of ['One', 'Two', 'Three']) insert(seed, large, name);
	const file = await saveXlsx(seed.edit.workbook);
	const a = peer(await loadXlsx(file), undefined, 1);
	const { models: map } = sharedWorkbook(a.doc).parts;
	// Someone with more space shares the third one too.
	const key = [...map.keys()].find((name) => !/[@+]$/.test(name))!;
	const third = `${key.split('/')[0]}/third`;
	a.doc.transact(() => {
		map.set(third, { ...(map.get(key) as object), name: 'Three' });
		map.set(`${third}@`, { ...(map.get(`${key}@`) as object), i: 9 });
		map.set(`${third}+`, true);
	});
	const b = peer(await loadXlsx(file), a, 2);
	expect(models(b).map((d) => [d.name, d.localOnly])).toEqual([
		['One', undefined],
		['Two', undefined],
		['Three', true],
	]);
	a.edit.deleteDrawing(0, 0);
	sync(a, b);
	for (const p of [a, b])
		expect(models(p).map((d) => [d.name, d.localOnly])).toEqual([
			['Two', undefined],
			['Three', undefined],
		]);
	expect([...a.errors, ...b.errors]).toEqual([]);
});

it('leaves out an entry whose file, scale or fields are not those of a model', () => {
	const a = peer(createWorkbook(), undefined, 1);
	insert(a);
	const {
		media,
		parts: { models: map },
	} = sharedWorkbook(a.doc);
	const key = [...map.keys()].find((name) => !/[@+]$/.test(name))!;
	const entry = map.get(key) as Record<string, unknown>;
	const linked = glb({ buffers: [{ uri: 'https://models.example/a.bin', byteLength: 1 }] });
	const text = new TextEncoder().encode('not a model');
	const put = (bytes: Uint8Array): string => {
		const hash = createHash('sha256').update(bytes).digest('hex');
		media.set(`object:${hash}`, bytes);
		return hash;
	};
	const wrong = 'a'.repeat(64);
	media.set(`object:${wrong}`, glb());
	for (const change of [
		{ file: put(linked) },
		{ file: put(text) },
		{ file: wrong },
		{ file: '../../evil' },
		{ name: 1 },
		{ metersPerModelUnit: -1 },
		{ partName: 'xl/workbook.xml' },
	]) {
		map.set(key, { ...entry, ...change });
		const b = peer(createWorkbook(), a, 2);
		expect(models(b)).toHaveLength(0);
		expect(b.leftOut).toEqual(['models.entry']);
		expect(b.edit.workbook.source?.parts.size ?? 0).toBe(0);
	}
	map.set(key, entry);
	expect(names(peer(createWorkbook(), a, 3))).toEqual(['Chair']);
});

it('adds the models of a room of an older build once', async () => {
	const old = peer(createWorkbook(), undefined, 9);
	old.room.dispose();
	sharedWorkbook(old.doc).meta.delete('models');
	const seed = peer(createWorkbook());
	insert(seed);
	const viewer = peer(await reopen(seed), old, 3, false);
	expect(names(viewer)).toEqual(['Chair']);
	expect(sharedWorkbook(viewer.doc).meta.has('models')).toBe(false);
	const a = peer(await reopen(seed), old, 1);
	const b = peer(await reopen(seed), old, 2);
	sync(a, b, viewer);
	viewer.gate(true);
	sync(a, b, viewer);
	for (const p of [a, b, viewer, peer(createWorkbook(), a, 7)]) {
		expect(names(p)).toEqual(['Chair']);
		expect(p.room.canUndo()).toBe(false);
		expect([...p.errors, ...p.leftOut]).toEqual([]);
	}
});
