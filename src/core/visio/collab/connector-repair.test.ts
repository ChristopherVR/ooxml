// The code that mends connectors is fetched beside the work of a binding: while the fetch hangs,
// sharing, undo and the person's own edits go on.
import { afterEach, expect, it, vi } from 'vitest';
import * as Y from 'yjs';
import { type VisioEdit, createVsdx, editVsdx, parseVsdx } from '../index';
import { type DrawingBinding, bindDrawingSession } from './bind';
import { connectorRepair } from './connector-repair';
import { makeEditor } from './test-support/peers';

const fetching = vi.hoisted(() => {
	let arrive = (): void => undefined;
	const arrived = new Promise<void>((resolve) => (arrive = resolve));
	return { asked: 0, arrived, arrive: () => arrive() };
});
vi.mock('./on-demand', async (original) => {
	fetching.asked++;
	await fetching.arrived;
	return original();
});

const bindings: DrawingBinding[] = [];
afterEach(() => {
	for (const binding of bindings.splice(0)) binding.dispose();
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
const move = (shapeId: string, x: number, y: number): VisioEdit => ({
	...on,
	type: 'move-shape',
	shapeId,
	x,
	y,
});

function join(doc: Y.Doc, bytes: Uint8Array, writes = true) {
	const side = makeEditor(bytes);
	const errors: unknown[] = [];
	const binding = bindDrawingSession(
		{ doc, synced: true, canWrite: () => writes, on: () => () => undefined },
		side.editor,
		{ onError: (error) => errors.push(error) },
	);
	bindings.push(binding);
	return { doc, side, binding, errors };
}
const link = (from: Y.Doc, to: Y.Doc) => Y.applyUpdate(to, Y.encodeStateAsUpdate(from), 'network');
const copyOf = (from: Y.Doc): Y.Doc => {
	const doc = new Y.Doc();
	link(from, doc);
	return doc;
};

it('shares, undoes and keeps edits while the code does not arrive, and mends when it does', async () => {
	let { bytes } = await editVsdx(await createVsdx(), [box('1', 4, 4), box('2', 7, 6)]);
	const connect = { begin: '1', end: '2' };
	const line = { ...on, type: 'create-line', shapeId: '3', beginX: 4, beginY: 4, endX: 7, endY: 6 };
	({ bytes } = await editVsdx(bytes, [{ ...line, connect } as VisioEdit]));
	const a = join(new Y.Doc(), bytes);
	await a.binding.idle();

	const reader = join(copyOf(a.doc), bytes, false);
	await reader.binding.idle();
	expect(fetching.asked).toBe(0);

	const b = join(copyOf(a.doc), bytes);
	await b.binding.idle();
	expect(fetching.asked).toBe(1);

	// Both move a shape of the connector at once, with the fetch still hanging.
	await a.side.edit(move('1', 2, 9));
	await b.side.edit(move('2', 9, 3));
	await a.binding.idle();
	await b.binding.idle();
	link(a.doc, b.doc);
	await b.binding.idle();
	// An edit made after that is not lost, and can be undone and made again.
	await b.side.edit(box('5', 1, 1));
	await b.binding.idle();
	const ids = async () => (await parseVsdx(b.side.bytes)).pages[0]!.shapes.map((s) => s.id);
	expect(await ids()).toContain('5');
	expect(await b.binding.undo()).toBe(true);
	expect(await ids()).not.toContain('5');
	expect(await b.binding.redo()).toBe(true);
	expect(await ids()).toContain('5');
	expect(connectorRepair()).toBeUndefined();

	fetching.arrive();
	await vi.waitFor(() => expect(connectorRepair()).toBeDefined());
	await b.binding.idle();
	const connector = (await parseVsdx(b.side.bytes)).pages[0]!.shapes.find((s) => s.id === '3')!;
	const { begin, end } = connector.lineEnds!;
	expect(connector.width).toBeCloseTo(Math.hypot(end.x - begin.x, end.y - begin.y), 9);
	expect(await ids()).toContain('5');
	expect([...a.errors, ...b.errors, ...reader.errors]).toEqual([]);
});
