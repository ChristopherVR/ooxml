// Drawings in a shared workbook from the moment it is joined: what people do with them counts at
// once, and only a drawing of someone else can wait for what it needs to be drawn.
import { readFileSync } from 'node:fs';
import path from 'node:path';
import * as Y from 'yjs';
import { describe, expect, it, vi } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { loadXlsxChartEngine } from '../chart-engine';
import { createEditSession } from '../edit/session';
import type { EditSession } from '../edit/types';
import { chartEngineState } from '../engine-state';
import { pictureAnchorAt } from '../layout/anchors';
import type { DrawingAnchor, DrawingObject, Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { buildChartEx } from '../ui/dialogs/insert-chart-ex-model';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { sharedWorkbook } from './schema';
import { type Peer, peer, sync } from './test-support/peers';

const at = (row: number, col = 1): DrawingAnchor => ({
	from: { row, col, rowOffset: 0, colOffset: 0 },
	ext: { cx: 900000, cy: 500000 },
});
const basics = (edit: EditSession): void => {
	edit.addShape(0, at(1), { kind: 'textBox', text: 'hi', name: 'Note' });
	edit.addShape(0, at(5), { kind: 'textBox', text: 'hello', name: 'Box' });
};
async function fileOf(build: (edit: EditSession) => void = basics): Promise<Uint8Array> {
	const workbook = createWorkbook();
	build(createEditSession(workbook));
	return saveXlsx(workbook);
}
const listOf = (p: Peer | Workbook, sheet = 0): DrawingObject[] =>
	('edit' in p ? p.edit.workbook : p).sheets[sheet]!.drawings;
const nameOf = (drawing: DrawingObject): string =>
	(drawing.kind === 'unsupported' ? drawing.shape?.name : 'name' in drawing && drawing.name) ||
	drawing.kind;
const indexOf = (p: Peer, name: string): number =>
	listOf(p).findIndex((drawing) => nameOf(drawing) === name);
/** Each drawing with its row and text, in the order they lie on each other. */
const shown = (p: Peer | Workbook, sheet = 0): string[] =>
	listOf(p, sheet).map((drawing) => {
		const body = JSON.stringify((drawing.kind === 'unsupported' && drawing.shape?.text) || {});
		const words = /"text":"([^"]*)"/.exec(body)?.[1];
		return `${nameOf(drawing)}@${drawing.anchor.from.row}${words ? `:${words}` : ''}`;
	});
const move = (p: Peer, name: string, row: number): void =>
	p.edit.setDrawingAnchor(0, indexOf(p, name), at(row));
const type = (p: Peer, name: string, text: string): void =>
	p.edit.setTextBoxText(0, indexOf(p, name), text);
const remove = (p: Peer, name: string): void => p.edit.deleteDrawing(0, indexOf(p, name));
const add = (p: Peer, name: string, row: number): void =>
	void p.edit.addShape(0, at(row), { kind: 'preset', preset: 'rect', name });
const value = (p: Peer, row: number) => p.edit.workbook.sheets[0]!.rows.get(row)?.get(0)?.value;
const clean = (...peers: Peer[]): void => {
	for (const p of peers) expect([...p.errors, ...p.leftOut, ...p.unread]).toEqual([]);
};

/** A room with the shapes of a file, and somebody with the same file who just joined. */
async function joined(meanwhile?: (a: Peer) => void, canWrite = true): Promise<[Peer, Peer]> {
	const bytes = await fileOf();
	const a = peer(await loadXlsx(bytes), undefined, 1);
	const doc = new Y.Doc();
	Y.applyUpdate(doc, Y.encodeStateAsUpdate(a.doc));
	meanwhile?.(a);
	return [a, peer(await loadXlsx(bytes), { ...a, doc }, 2, canWrite)];
}

describe('a new room', () => {
	it('has the drawings of the file at once, and none of a second joiner', async () => {
		const bytes = await fileOf();
		const a = peer(await loadXlsx(bytes), undefined, 1);
		remove(a, 'Note');
		const b = peer(await loadXlsx(bytes), a, 2);
		for (const p of [a, b]) expect(shown(p)).toEqual(['Box@5:hello']);
		a.room.undo();
		sync(a, b);
		a.room.dispose();
		const c = peer(createWorkbook(), b, 3);
		for (const p of [a, b, c]) expect(shown(p)).toEqual(['Note@1:hi', 'Box@5:hello']);
		expect(shown(await loadXlsx(await saveXlsx(c.edit.workbook)))).toEqual(shown(a));
		clean(a, b, c);
	});
});

describe('an edit right after joining', () => {
	const edits: [string, (p: Peer) => void, string[]][] = [
		['a move', (p) => move(p, 'Note', 9), ['Note@9:hi', 'Box@5:hello']],
		['a text', (p) => type(p, 'Box', 'mine'), ['Note@1:hi', 'Box@5:mine']],
		['a deletion', (p) => remove(p, 'Note'), ['Box@5:hello']],
		['a new shape', (p) => add(p, 'New', 12), ['Note@1:hi', 'Box@5:hello', 'New@12']],
		['an order', (p) => void p.edit.reorderDrawing(0, 0, 1), ['Box@5:hello', 'Note@1:hi']],
		['rows above', (p) => p.edit.insertRows(0, 3, 2), ['Note@1:hi', 'Box@7:hello']],
	];
	it.each(edits)('reaches the others, undone and made again too: %s', async (_n, change, made) => {
		const [a, b] = await joined();
		const first = shown(b);
		change(b);
		sync(a, b);
		for (const p of [a, b]) expect(shown(p)).toEqual(made);
		for (const expected of [first, made]) {
			expect(expected === made ? b.room.redo() : b.room.undo()).toBe(true);
			sync(a, b);
			for (const p of [a, b]) expect(shown(p)).toEqual(expected);
		}
		clean(a, b);
	});

	it('goes together with what the others did meanwhile', async () => {
		const [a, b] = await joined((p) => {
			move(p, 'Box', 7);
			add(p, 'A', 15);
		});
		move(b, 'Note', 9);
		type(b, 'Box', 'mine');
		add(b, 'B', 20);
		sync(a, b);
		expect(shown(a)).toEqual(shown(b));
		expect([...shown(b)].sort()).toEqual(['A@15', 'B@20', 'Box@7:mine', 'Note@9:hi']);
		for (let n = 0; n < 3; n++) b.room.undo();
		sync(a, b);
		expect(shown(a)).toEqual(shown(b));
		expect([...shown(b)].sort()).toEqual(['A@15', 'Box@7:hello', 'Note@1:hi']);
		clean(a, b);
	});

	it('comes back with the sheet it was made on', async () => {
		const [a, b] = await joined();
		b.edit.addSheet('Other');
		type(b, 'Note', 'mine');
		b.edit.duplicateSheet(0);
		b.edit.deleteSheet(0);
		sync(a, b);
		for (const p of [a, b]) expect(shown(p)).toEqual(['Note@1:mine', 'Box@5:hello']);
		b.room.undo();
		sync(a, b);
		for (const p of [a, b])
			for (const sheet of [0, 1]) expect(shown(p, sheet)).toEqual(['Note@1:mine', 'Box@5:hello']);
		clean(a, b);
	});

	it('is kept beside entries nobody can read', async () => {
		const [a, b] = await joined((p) => {
			const { parts } = sharedWorkbook(p.doc);
			parts.shapes.set('1-0/bad', { toString: 1 });
			parts.shapes.set('1-0/bad@', [1n]);
		});
		Y.applyUpdate(b.doc, Y.encodeStateAsUpdate(a.doc));
		move(b, 'Note', 9);
		remove(b, 'Box');
		sync(a, b);
		for (const p of [a, b]) expect(shown(p)).toEqual(['Note@9:hi']);
		expect(sharedWorkbook(b.doc).parts.shapes.has('1-0/bad')).toBe(true);
		expect([...a.errors, ...b.errors]).toEqual([]);
	});

	it('waits while the room does not take it, also when the room syncs again', async () => {
		const [a, b] = await joined(undefined, false);
		move(b, 'Note', 9);
		b.edit.setCellValue(0, 8, 0, 'kept');
		b.syncAgain();
		sync(a, b);
		expect(shown(a)).toEqual(['Note@1:hi', 'Box@5:hello']);
		b.gate(true);
		sync(a, b);
		for (const p of [a, b]) {
			expect(shown(p)).toEqual(['Note@9:hi', 'Box@5:hello']);
			expect(value(p, 8)).toBe('kept');
		}
		clean(a, b);
	});
});

function glb(): Uint8Array {
	const json = new TextEncoder().encode('{"asset":{"version":"2.0"}} ');
	const data = new Uint8Array(20 + json.length);
	const view = new DataView(data.buffer);
	[0x46546c67, 2, data.length, json.length, 0x4e4f534a].forEach((word, n) =>
		view.setUint32(n * 4, word, true),
	);
	data.set(json, 20);
	return data;
}

it('sends a 3D model that is inserted right after joining, with its bytes', () => {
	const a = peer(createWorkbook(), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	a.edit.insertLocalObject(0, {
		kind: 'model3d',
		name: 'Chair',
		bytes: glb(),
		preview: encodePng(1, 1, Uint8Array.of(1, 2, 3)),
		anchor: pictureAnchorAt({ row: 2, col: 3 }, 180, 120),
	});
	sync(a, b);
	const [model] = listOf(b);
	expect(shown(b)).toEqual(['Chair@2']);
	expect(model?.kind === 'model3d' && b.edit.workbook.source?.parts.get(model.partName!)).toEqual(
		glb(),
	);
	clean(a, b);
});

it('has a SmartArt graphic of its own file back at once when its deletion is undone', async () => {
	const file = path.join(import.meta.dirname, '..', '__fixtures__', 'excel-smartart.xlsx');
	const bytes = new Uint8Array(readFileSync(file));
	const a = peer(await loadXlsx(bytes), undefined, 1);
	const b = peer(await loadXlsx(bytes), a, 2);
	const index = listOf(b).findIndex(({ kind }) => kind === 'smartArt');
	const before = structuredClone(listOf(b)[index]);
	b.edit.deleteDrawing(0, index);
	b.room.undo();
	expect(listOf(b)[index]).toEqual(before);
	sync(a, b);
	expect(listOf(a)[index]).toEqual(before);
	clean(a, b);
});

describe('an extended chart of someone else before the chart engine has loaded', () => {
	const addFunnel = ({ edit }: Peer): void => {
		for (const [row, amount] of [4, 2, 1].entries()) {
			edit.setCellValue(0, row, 0, `Step ${row}`);
			edit.setCellValue(0, row, 1, amount);
		}
		const range = { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } };
		edit.addChartEx(0, buildChartEx(edit.workbook, 0, range, 'funnel'));
	};
	/** A room with one, and the page of someone that has met no chart. */
	async function charted(): Promise<Peer> {
		await loadXlsxChartEngine();
		const a = peer(createWorkbook(), undefined, 1);
		addFunnel(a);
		chartEngineState.kit = undefined;
		chartEngineState.loading = undefined;
		return a;
	}
	const reload = async (): Promise<void> => {
		chartEngineState.loading = undefined;
		await loadXlsxChartEngine();
	};

	it('is shown once it has, and is not taken for deleted until then', async () => {
		const a = await charted();
		const b = peer(createWorkbook(), a, 2);
		expect(listOf(b)).toEqual([]);
		add(b, 'Mine', 20);
		b.edit.duplicateSheet(0);
		b.room.undo();
		await vi.waitFor(() => expect(listOf(b)).toHaveLength(2));
		sync(a, b);
		for (const p of [a, b]) expect(listOf(p).map(nameOf).sort()).toEqual(['Mine', 'unsupported']);
		clean(a, b);
	});

	it('does not take back edits that are still to be sent', async () => {
		const a = await charted();
		const b = peer(createWorkbook(), a, 2, false);
		await loadXlsxChartEngine();
		addFunnel(b);
		await new Promise((resolve) => setTimeout(resolve, 0));
		expect(listOf(b)).toHaveLength(1);
		b.gate(true);
		sync(a, b);
		for (const p of [a, b]) expect(listOf(p)).toHaveLength(2);
		clean(a, b);
	});

	it('is named as left out when the engine does not load, and tried again', async () => {
		const a = await charted();
		chartEngineState.loading = Promise.reject(new Error('offline'));
		const b = peer(createWorkbook(), a, 2);
		await vi.waitFor(() => expect(b.leftOut).toEqual(['chartex.entry']));
		expect(sharedWorkbook(b.doc).parts.chartex.size).toBe(sharedWorkbook(a.doc).parts.chartex.size);
		await reload();
		a.edit.setDrawingAnchor(0, 0, at(30));
		sync(a, b);
		expect(shown(b)).toEqual(['unsupported@30']);
		expect(b.errors).toEqual([]);
	});
});
