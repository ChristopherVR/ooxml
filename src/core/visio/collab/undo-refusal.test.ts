// Undo writes to the room, so it needs what any other edit needs: a session that may write, and a
// room this build can read.
import * as Y from 'yjs';
import { afterEach, describe, expect, it } from 'vitest';
import { createVsdx } from '../index';
import { type DrawingBinding, bindDrawingSession } from './bind';
import { SchemaVersionError } from './schema';
import { makeEditor } from './test-support/peers';

let binding: DrawingBinding | undefined;
afterEach(() => binding?.dispose());

async function edited() {
	const doc = new Y.Doc();
	const side = makeEditor(await createVsdx());
	const access = { write: true };
	const errors: unknown[] = [];
	const bound = (binding = bindDrawingSession(
		{ doc, synced: true, canWrite: () => access.write, on: () => () => undefined },
		side.editor,
		{ onError: (error) => errors.push(error) },
	));
	await bound.idle();
	await side.edit({
		type: 'create-rectangle',
		pageId: '0',
		shapeId: '1',
		x: 2,
		y: 2,
		width: 1,
		height: 1,
	});
	await bound.idle();
	return { doc, access, errors, bound };
}

describe('undo in a room that takes no writes', () => {
	it('does nothing while the session may not write, and works again after', async () => {
		const { doc, access, bound } = await edited();
		const before = Y.encodeStateVector(doc);
		access.write = false;
		expect(await bound.undo()).toBe(false);
		expect(Y.encodeStateVector(doc)).toEqual(before);
		expect(doc.getMap('visio:shapes').size).toBe(1);
		access.write = true;
		expect(await bound.undo()).toBe(true);
		expect(doc.getMap('visio:shapes').size).toBe(0);
		access.write = false;
		expect(await bound.redo()).toBe(false);
	});

	it('leaves a room of another schema version alone', async () => {
		const { doc, errors, bound } = await edited();
		doc.transact(() => doc.getMap('visio:meta').set('v', 99), 'someone');
		expect(await bound.undo()).toBe(false);
		expect(doc.getMap('visio:shapes').size).toBe(1);
		expect(errors).toEqual([expect.any(SchemaVersionError)]);
	});
});
