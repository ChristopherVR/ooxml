// The awareness filter of the reference server: ownership of client ids and the work one message may cost.
import assert from 'node:assert/strict';
import { describe, it } from 'node:test';
import * as decoding from 'lib0/decoding';
import * as encoding from 'lib0/encoding';
import { filterAwareness } from './guards.mjs';

const update = (ids) => {
	const encoder = encoding.createEncoder();
	encoding.writeVarUint(encoder, ids.length);
	for (const id of ids) {
		encoding.writeVarUint(encoder, id);
		encoding.writeVarUint(encoder, 1);
		encoding.writeVarString(encoder, '{}');
	}
	return encoding.toUint8Array(encoder);
};
const idsOf = (bytes) => {
	const decoder = decoding.createDecoder(bytes);
	const count = decoding.readVarUint(decoder);
	const ids = [];
	for (let i = 0; i < count; i++) {
		ids.push(decoding.readVarUint(decoder));
		decoding.readVarUint(decoder);
		decoding.readVarString(decoder);
	}
	return ids;
};

describe('filterAwareness', () => {
	it('claims free ids up to the per-connection cap and ignores ids of other connections', () => {
		const owners = new Map([[99, {}]]);
		const conn = {};
		const kept = filterAwareness(update([1, 2, 99, 3]), conn, owners, { maxOwned: 2 });
		assert.deepEqual(idsOf(kept.update), [1, 2]);
		assert.equal(owners.get(1), conn);
		assert.equal(owners.has(3), false);
	});

	it('counts ids the connection already owns toward its cap', () => {
		const conn = {};
		const owners = new Map([[1, conn]]);
		const kept = filterAwareness(update([1, 2, 3]), conn, owners, { maxOwned: 2 });
		assert.deepEqual(idsOf(kept.update), [1, 2]);
	});

	it('ignores, without closing, a list longer than a connection can speak for (a y-websocket echo)', () => {
		const owners = new Map();
		const result = filterAwareness(
			update(Array.from({ length: 257 }, (_, i) => i + 1)),
			{},
			owners,
		);
		assert.deepEqual(result, { ignored: true });
		assert.equal(owners.size, 0);
	});

	it('does not read a hostile count that the bytes cannot hold', () => {
		const encoder = encoding.createEncoder();
		encoding.writeVarUint(encoder, 2 ** 31);
		assert.deepEqual(filterAwareness(encoding.toUint8Array(encoder), {}, new Map()), {
			ignored: true,
		});
	});

	it('keeps the cap with many connections already holding ids', () => {
		const owners = new Map();
		for (let c = 0; c < 500; c++) for (let k = 0; k < 8; k++) owners.set(1_000_000 + c * 8 + k, {});
		const kept = filterAwareness(update(Array.from({ length: 256 }, (_, i) => i + 1)), {}, owners);
		assert.equal(idsOf(kept.update).length, 8);
	});
});
