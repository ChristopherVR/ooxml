import * as encoding from 'lib0/encoding';
import { Awareness } from 'y-protocols/awareness';
import * as Y from 'yjs';

import { applyUpdateSafe } from '../../../collab/codec';
import { createTransportProvider, MESSAGE_AWARENESS } from '../../../collab/transport-provider';
import type { TransportHandlers } from '../../../collab/provider';
import type { SecurityCase } from '../case';

/** One client declaring `count` garbage-collected ranges of length one: two bytes each. */
function manyStructsUpdate(count: number): Uint8Array {
	const e = encoding.createEncoder();
	encoding.writeVarUint(e, 1);
	encoding.writeVarUint(e, count);
	encoding.writeVarUint(e, 1);
	encoding.writeVarUint(e, 0);
	for (let i = 0; i < count; i++) {
		encoding.writeUint8(e, 0);
		encoding.writeVarUint(e, 1);
	}
	encoding.writeVarUint(e, 0);
	return encoding.toUint8Array(e);
}

/** An awareness message announcing `count` clients, each with an empty state. */
function crowdedAwareness(count: number): Uint8Array {
	const body = encoding.createEncoder();
	encoding.writeVarUint(body, count);
	for (let i = 0; i < count; i++) {
		encoding.writeVarUint(body, 1000 + i);
		encoding.writeVarUint(body, 1);
		encoding.writeVarString(body, '{}');
	}
	const frame = encoding.createEncoder();
	encoding.writeVarUint(frame, MESSAGE_AWARENESS);
	encoding.writeVarUint8Array(frame, encoding.toUint8Array(body));
	return encoding.toUint8Array(frame);
}

/** An awareness message announcing `count` clients whose state is null. */
function nullStateAwareness(from: number, count: number): Uint8Array {
	const body = encoding.createEncoder();
	encoding.writeVarUint(body, count);
	for (let i = 0; i < count; i++) {
		encoding.writeVarUint(body, from + i);
		encoding.writeVarUint(body, 1);
		encoding.writeVarString(body, 'null');
	}
	const frame = encoding.createEncoder();
	encoding.writeVarUint(frame, MESSAGE_AWARENESS);
	encoding.writeVarUint8Array(frame, encoding.toUint8Array(body));
	return encoding.toUint8Array(frame);
}

export const cases: readonly SecurityCase[] = [
	{
		name: 'a small update declaring millions of structs is refused before the document allocates them',
		limits: { ms: 2_000, heapMb: 96 },
		run() {
			const doc = new Y.Doc();
			const result = applyUpdateSafe(doc, manyStructsUpdate(3_000_000));
			return {
				ok: result.ok,
				code: result.ok ? null : result.code,
				clients: doc.store.clients.size,
			};
		},
		expected: { ok: false, code: 'too-large', clients: 0 },
	},
	{
		name: 'a peer announcing a hundred thousand presence clients does not fill the awareness table',
		limits: { ms: 2_000, heapMb: 96 },
		run() {
			let handlers: TransportHandlers | undefined;
			const doc = new Y.Doc();
			const awareness = new Awareness(doc);
			const provider = createTransportProvider(
				{ doc, awareness, roomId: 'room' },
				{
					transport: {
						connect: (next) => {
							handlers = next;
							next.open();
						},
						send: () => {},
						disconnect: () => {},
					},
				},
			);
			const errors: string[] = [];
			provider.on('error', (error) => errors.push(error.message.slice(0, 24)));
			provider.connect();
			handlers?.message(crowdedAwareness(100_000));
			return { states: awareness.getStates().size, errors, status: provider.status };
		},
		expected: { states: 1, errors: ['awareness update dropped'], status: 'connected' },
	},
	{
		name: 'peers announcing null-state clients do not grow the awareness clock table without limit',
		limits: { ms: 2_000, heapMb: 96 },
		run() {
			let handlers: TransportHandlers | undefined;
			const awareness = new Awareness(new Y.Doc());
			const provider = createTransportProvider(
				{ doc: awareness.doc, awareness, roomId: 'room' },
				{
					transport: {
						connect: (next) => {
							handlers = next;
							next.open();
						},
						send: () => {},
						disconnect: () => {},
					},
				},
			);
			provider.on('error', () => {});
			provider.connect();
			for (let round = 0; round < 20; round++)
				handlers?.message(nullStateAwareness(100_000 + round * 1024, 1024));
			return { bounded: awareness.meta.size <= 4097, status: provider.status };
		},
		expected: { bounded: true, status: 'connected' },
	},
];
