// The repairs of connectors on rooms that hold what several people, or a forged peer, wrote: they
// come to an end, and leave alone what nobody in the room changed.
import { afterEach, describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { type VisioConnectorRoute, type VisioEdit, createVsdx, editVsdx } from '../index';
import { type CellEntry, sharedDrawing } from './schema';
import { linkedPeers } from './test-support/linked-peers';
import { unsettled } from './test-support/workable';
import { RoomMemory } from './memory';
import { repairDrawing } from './repair';
import { repairConnectors } from './repair-lines';

const docs: Y.Doc[] = [];
afterEach(() => {
	for (const doc of docs.splice(0)) doc.destroy();
});

const on = { pageId: '0' } as const;
const box = (shapeId: string, x: number, y: number): VisioEdit => ({
	...on,
	type: 'create-rectangle',
	shapeId,
	x,
	y,
	width: 1,
	height: 1,
});

/** A room with boxes 1 and 2 and connector 3 between them, as two people would share it. */
async function shared(route: VisioConnectorRoute = 'straight') {
	let { bytes } = await editVsdx(await createVsdx(), [box('1', 4, 4), box('2', 7, 6)]);
	const line = { ...on, type: 'create-line', shapeId: '3', beginX: 4, beginY: 4, endX: 7, endY: 6 };
	const connect = { begin: '1', end: '2' };
	({ bytes } = await editVsdx(bytes, [{ ...line, connect, route } as VisioEdit]));
	const room = await linkedPeers(1, bytes);
	const doc = new Y.Doc();
	docs.push(doc);
	Y.applyUpdate(doc, Y.encodeStateAsUpdate(room.peers[0]!.session.doc));
	room.destroy();
	const drawing = sharedDrawing(doc);
	const full = [...drawing.shapes.keys()].find((key) => drawing.cells.has(`${key}/c/BeginX`))!;
	const cell = (path: string) => drawing.cells.get(`${full}/${path}`) as CellEntry;
	const section = 's/Geometry:0';
	return {
		doc,
		drawing,
		full,
		section,
		cell,
		value: (path: string) => /\sV=["']([^"']*)/.exec(cell(path).xml!)![1]!,
		/** Writes a value, as someone in the room (`p`) or as the file had it. */
		set(path: string, value: number | string, here = true): void {
			const { p: _p, ...entry } = cell(path);
			const xml = entry.xml!.replace(/(\sV=["'])[^"']*/, `$1${value}`);
			drawing.cells.set(`${full}/${path}`, { ...entry, xml, ...(here ? { p: '' } : {}) });
		},
		repair(): void {
			const memory = new RoomMemory(drawing);
			doc.transact(() => {
				repairDrawing(drawing, memory);
				repairConnectors(drawing, memory);
			});
		},
	};
}

describe('repairing connectors', () => {
	it.each(['straight', 'right-angle', 'curved'] as const)(
		'changes nothing in a room nobody has changed (%s)',
		async (route) => {
			const room = await shared(route);
			expect(unsettled(room.doc)).toEqual([]);
			// The editor's own path is one the repair would draw or accept.
			room.set('c/BeginX', room.value('c/BeginX'));
			expect(unsettled(room.doc)).toEqual([]);
		},
	);

	it.each(['straight', 'right-angle', 'curved'] as const)(
		'has nothing left to do the second time (%s)',
		async (route) => {
			const ends = { BeginX: 0, BeginY: 0, EndX: 8e5, EndY: 8e5 };
			for (const change of [{ EndX: 9, EndY: 1.5 }, { EndX: 4 }, ends, { BeginX: -9e5 }]) {
				const room = await shared(route);
				for (const [name, value] of Object.entries(change)) room.set(`c/${name}`, value);
				expect(unsettled(room.doc, 2)).toEqual([]);
			}
		},
	);

	it('writes the MoveTo row of a path that lost it, once', async () => {
		const room = await shared('right-angle');
		room.set('c/EndX', 9);
		for (const key of [...room.drawing.cells.keys()])
			if (key.startsWith(`${room.full}/${room.section}/r/1`)) room.drawing.cells.delete(key);
		room.repair();
		expect(room.cell(`${room.section}/r/1`).open).toContain('MoveTo');
		expect(unsettled(room.doc)).toEqual([]);
	});

	it('draws a curve again whose control points are from another version', async () => {
		const room = await shared('curved');
		const path = `${room.section}/r/2/c/E`;
		room.set('c/EndX', room.value('c/EndX'));
		room.set(path, 'NURBS(1,3,1,1,40,40,0,1,-40,-40,0,1)');
		room.repair();
		expect(room.value(path)).not.toContain('40');
		expect(room.cell(path).xml).toContain('U="NURBS"');
		expect(unsettled(room.doc)).toEqual([]);
	});

	it('leaves a stale line alone that nobody in the room changed', async () => {
		const room = await shared();
		room.set('c/EndX', 9, false);
		expect(unsettled(room.doc)).toEqual([]);
	});

	it('mends a stale line whose only trace of an edit here is its angle', async () => {
		const room = await shared();
		room.set('c/EndX', 9, false);
		room.set('c/Angle', room.value('c/Angle'));
		room.repair();
		expect(Number(room.value('c/Width'))).toBeCloseTo(
			Math.hypot(9 - Number(room.value('c/BeginX')), 2),
			6,
		);
		expect(unsettled(room.doc)).toEqual([]);
	});

	it('leaves a path of other rows or of two sections alone', async () => {
		const other = await shared('right-angle');
		other.set('c/EndX', 9);
		const row = `${other.full}/${other.section}/r/2`;
		const entry = other.drawing.cells.get(row) as CellEntry;
		other.drawing.cells.set(row, { ...entry, open: entry.open!.replace('LineTo', 'RelLineTo') });
		const two = await shared('right-angle');
		two.set('c/EndX', 9);
		const second = { pos: 1e6, open: '<Section N="Geometry" IX="1">' };
		two.drawing.cells.set(`${two.full}/s/Geometry:1`, second);
		for (const room of [other, two]) {
			const x = room.value(`${room.section}/r/2/c/X`);
			room.repair();
			expect(room.value(`${room.section}/r/2/c/X`)).toBe(x);
			expect(Number(room.value('c/Width'))).toBeCloseTo(9 - Number(room.value('c/BeginX')), 9);
		}
	});
});

describe('a group that says where its members go', () => {
	it.each(['nowhere', 'itself', 'a member', 'each other'])('to %s: the page', async (kind) => {
		const { drawing, doc, repair } = await shared();
		const [one, two] = [...drawing.shapes.keys()] as [string, string];
		const scope = one.slice(0, one.indexOf('/') + 1);
		const key = (full: string) => full.slice(scope.length);
		const put = (full: string, parent: string) =>
			drawing.shapes.set(full, { ...(drawing.shapes.get(full) as object), parent });
		put(one, 'gone');
		if (kind === 'a member') put(two, key(one));
		const up = { nowhere: 'never', itself: key(one), 'a member': key(two), 'each other': 'back' };
		drawing.dead.set(`${scope}gone`, { up: up[kind as keyof typeof up] });
		if (kind === 'each other') drawing.dead.set(`${scope}back`, { up: 'gone' });
		repair();
		expect((drawing.shapes.get(one) as { parent?: string }).parent).toBeUndefined();
		expect(unsettled(doc)).toEqual([]);
	});
});
