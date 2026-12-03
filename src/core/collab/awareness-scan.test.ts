import * as encoding from 'lib0/encoding';
import { Awareness } from 'y-protocols/awareness';
import * as Y from 'yjs';
import { describe, expect, it } from 'vitest';

import { scanAwarenessFor, scanAwarenessUpdate } from './awareness-scan';
import type { Transport, TransportHandlers } from './provider';
import { createTransportProvider, MESSAGE_AWARENESS } from './transport-provider';

const awarenessUpdate = (entries: readonly { id: number; json: string }[]): Uint8Array => {
	const body = encoding.createEncoder();
	encoding.writeVarUint(body, entries.length);
	for (const { id, json } of entries) {
		encoding.writeVarUint(body, id);
		encoding.writeVarUint(body, 1);
		encoding.writeVarString(body, json);
	}
	return encoding.toUint8Array(body);
};

const frame = (update: Uint8Array): Uint8Array => {
	const out = encoding.createEncoder();
	encoding.writeVarUint(out, MESSAGE_AWARENESS);
	encoding.writeVarUint8Array(out, update);
	return encoding.toUint8Array(out);
};

const none = { has: () => false, size: 0 };

describe('scanAwarenessUpdate', () => {
	it('accepts ordinary presence', () => {
		const update = awarenessUpdate([{ id: 5, json: '{"presence":{"name":"Ann"}}' }]);
		expect(scanAwarenessUpdate(update, none)).toEqual({ ok: true });
	});

	it('refuses more clients than the entry limit before reading them', () => {
		const huge = encoding.createEncoder();
		encoding.writeVarUint(huge, 2 ** 30);
		const result = scanAwarenessUpdate(encoding.toUint8Array(huge), none);
		expect(result.ok).toBe(false);
	});

	it('refuses a state over the character limit', () => {
		const update = awarenessUpdate([{ id: 1, json: `"${'x'.repeat(100)}"` }]);
		expect(scanAwarenessUpdate(update, none, { maxAwarenessStateChars: 50 }).ok).toBe(false);
		expect(scanAwarenessUpdate(update, none, { maxAwarenessStateChars: 200 }).ok).toBe(true);
	});

	it('counts only unknown clients toward the peer budget', () => {
		const update = awarenessUpdate([
			{ id: 1, json: '{}' },
			{ id: 2, json: '{}' },
		]);
		const known = { has: (id: number) => id === 1, size: 3 };
		expect(scanAwarenessUpdate(update, known, { maxAwarenessPeers: 4 }).ok).toBe(true);
		expect(scanAwarenessUpdate(update, known, { maxAwarenessPeers: 3 }).ok).toBe(false);
	});

	it('refuses a truncated update', () => {
		const update = awarenessUpdate([{ id: 1, json: '{"a":1}' }]);
		expect(scanAwarenessUpdate(update.subarray(0, update.length - 3), none).ok).toBe(false);
	});
});

describe('transport provider awareness budget', () => {
	function setup(options: Partial<Parameters<typeof createTransportProvider>[1]> = {}) {
		let handlers!: TransportHandlers;
		const transport: Transport = {
			connect: (next) => {
				handlers = next;
				next.open();
			},
			send: () => {},
			disconnect: () => {},
		};
		const doc = new Y.Doc();
		const awareness = new Awareness(doc);
		const provider = createTransportProvider(
			{ doc, awareness, roomId: 'room' },
			{ transport, ...options },
		);
		const errors: string[] = [];
		provider.on('error', (error) => errors.push(error.message));
		provider.connect();
		return { awareness, provider, errors, deliver: (data: Uint8Array) => handlers.message(data) };
	}

	it('drops an over-budget update, reports it and keeps syncing', () => {
		const { awareness, provider, errors, deliver } = setup({ maxAwarenessEntries: 4 });
		const many = Array.from({ length: 5 }, (_, i) => ({ id: 100 + i, json: '{}' }));
		deliver(frame(awarenessUpdate(many)));
		expect(awareness.getStates().size).toBe(1);
		expect(errors[0]).toContain('awareness update dropped');
		expect(provider.status).toBe('connected');
		deliver(frame(awarenessUpdate([{ id: 200, json: '{"a":1}' }])));
		expect(awareness.getStates().size).toBe(2);
	});

	it('does not let remote clients grow the tracked states past the peer budget', () => {
		const { awareness, errors, deliver } = setup({ maxAwarenessPeers: 3 });
		deliver(
			frame(
				awarenessUpdate([
					{ id: 11, json: '{}' },
					{ id: 12, json: '{}' },
				]),
			),
		);
		deliver(frame(awarenessUpdate([{ id: 13, json: '{}' }])));
		expect(awareness.getStates().size).toBe(3);
		expect(errors).toHaveLength(1);
	});
});

describe('awareness clock table budget', () => {
	const nullStates = (from: number, n: number) =>
		awarenessUpdate(Array.from({ length: n }, (_, i) => ({ id: from + i, json: 'null' })));

	it('counts ids whose state is null, which y-protocols still records in meta', () => {
		const awareness = new Awareness(new Y.Doc());
		let refused = false;
		for (let round = 0; round < 10; round++) {
			const update = nullStates(10_000 + round * 100, 100);
			const scan = scanAwarenessFor(awareness, update, { maxAwarenessPeers: 300 });
			if (!scan.ok) {
				refused = true;
				break;
			}
			// What the provider does with an accepted update.
			for (let i = 0; i < 100; i++)
				awareness.meta.set(10_000 + round * 100 + i, { clock: 1, lastUpdated: Date.now() });
		}
		expect(refused).toBe(true);
		expect(awareness.meta.size).toBeLessThanOrEqual(301);
	});

	it('prunes stale dead entries so honest churn does not exhaust the budget', () => {
		const awareness = new Awareness(new Y.Doc());
		for (let i = 0; i < 250; i++) awareness.meta.set(500 + i, { clock: 1, lastUpdated: 0 });
		const update = nullStates(9000, 100);
		const scan = scanAwarenessFor(awareness, update, { maxAwarenessPeers: 300 }, 100_000);
		expect(scan.ok).toBe(true);
		expect(awareness.meta.has(awareness.clientID)).toBe(true);
		expect(awareness.meta.size).toBe(1);
	});
});
