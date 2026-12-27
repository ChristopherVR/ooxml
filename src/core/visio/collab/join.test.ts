// Someone who joins a shared drawing must get a package that opens, whatever they had open before.
// The drawing was saved by Visio: its package names a thumbnail, which stays on the author's
// device, and its pages name the master they use.
import { readFileSync } from 'node:fs';
import { afterEach, describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { createVsdx, parseVsdx } from '../index';
import { type DrawingBinding, bindDrawingSession } from './bind';
import { makeEditor } from './test-support/peers';

const drawing = (): Uint8Array =>
	new Uint8Array(
		readFileSync(new URL('../__fixtures__/group-glued-connector.vsdx', import.meta.url)),
	);
const bindings: DrawingBinding[] = [];
afterEach(() => {
	for (const binding of bindings.splice(0)) binding.dispose();
});

async function member(seed: Uint8Array | undefined, room?: Y.Doc) {
	const doc = new Y.Doc();
	if (room) Y.applyUpdate(doc, Y.encodeStateAsUpdate(room), 'network');
	const side = makeEditor(seed);
	const errors: unknown[] = [];
	const binding = bindDrawingSession(
		{ doc, synced: true, canWrite: () => true, on: () => () => undefined },
		side.editor,
		{ onError: (error) => errors.push(error) },
	);
	bindings.push(binding);
	await binding.idle();
	expect(errors).toEqual([]);
	return { doc, side };
}

describe('joining a drawing that Visio saved', () => {
	it.each([
		['nothing', async () => undefined],
		['a new drawing', async () => createVsdx()],
		['the same drawing', async () => drawing()],
	])('opens for someone who had %s open', async (_, seed) => {
		const author = await member(drawing());
		const joined = await member(await seed(), author.doc);
		await expect.poll(() => joined.side.applied).toBeGreaterThan(0);
		const page = (await parseVsdx(joined.side.bytes)).pages[0]!;
		expect(page.shapes.map((shape) => shape.id)).toEqual(
			(await parseVsdx(drawing())).pages[0]!.shapes.map((shape) => shape.id),
		);
	});
});
