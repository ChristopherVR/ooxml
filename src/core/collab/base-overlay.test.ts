import { describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { openBaseOverlay } from './base-overlay';

function options() {
	const seed = new Y.Doc();
	seed.getText('title').insert(0, 'Original');
	seed.getMap('metadata').set('payload', 'a'.repeat(300_000));
	const base = Y.encodeStateAsUpdate(seed);
	seed.destroy();
	return { room: new Y.Doc(), base, baseId: 'v1', onError: vi.fn() };
}

function copy(room: Y.Doc): Y.Doc {
	const result = new Y.Doc();
	Y.applyUpdate(result, Y.encodeStateAsUpdate(room));
	return result;
}

describe('openBaseOverlay', () => {
	it('restores concurrent first edits, a deletion and metadata without seeding the room', () => {
		const o = options();
		const a = openBaseOverlay({ ...o, initialize: true });
		const peer = copy(o.room);
		const b = openBaseOverlay({ ...o, room: peer });
		a.doc.getText('title').insert(0, 'A');
		b.doc.getText('title').insert(8, 'B');
		b.doc.getMap('metadata').delete('payload');
		Y.applyUpdate(peer, Y.encodeStateAsUpdate(o.room));
		Y.applyUpdate(o.room, Y.encodeStateAsUpdate(peer));
		const persisted = Y.encodeStateAsUpdate(o.room);
		expect(persisted.length).toBeLessThan(1024);
		expect(Y.encodeStateAsUpdate(peer)).toEqual(persisted);
		expect(a.doc.getText('title').toString()).toBe('AOriginalB');
		expect(b.doc.getText('title').toString()).toBe('AOriginalB');
		a.destroy();
		b.destroy();
		const reopened = openBaseOverlay({ ...o, room: copy(o.room) });
		expect(reopened.doc.getText('title').toString()).toBe('AOriginalB');
		expect(reopened.doc.getMap('metadata').has('payload')).toBe(false);
		expect(o.onError).not.toHaveBeenCalled();
		reopened.destroy();
	});

	it('reopens after two hosts independently initialize the same base and edit before syncing', () => {
		const o = options();
		const peer = new Y.Doc();
		const a = openBaseOverlay({ ...o, initialize: true });
		const b = openBaseOverlay({ ...o, room: peer, initialize: true });
		a.doc.getText('title').insert(0, 'A');
		b.doc.getText('title').insert(8, 'B');
		Y.applyUpdate(peer, Y.encodeStateAsUpdate(o.room));
		Y.applyUpdate(o.room, Y.encodeStateAsUpdate(peer));
		expect(o.onError).not.toHaveBeenCalled();
		a.destroy();
		b.destroy();
		for (const room of [o.room, peer]) {
			const reopened = openBaseOverlay({ ...o, room: copy(room) });
			expect(reopened.doc.getText('title').toString()).toBe('AOriginalB');
			reopened.destroy();
		}
	});

	it('never silently initializes on join, replaces a room or accepts a different seed', () => {
		const o = options();
		expect(() => openBaseOverlay({ ...o, room: new Y.Doc() })).toThrow(/base/u);
		openBaseOverlay({ ...o, initialize: true }).destroy();
		expect(() => openBaseOverlay({ ...o, initialize: true })).toThrow(/new room/u);
		expect(() => openBaseOverlay({ ...o, base: options().base })).toThrow(/mismatched/u);
		expect(() => openBaseOverlay({ ...o, baseId: 'v2' })).toThrow(/mismatched/u);
	});

	it('stops both directions on refusal without losing the unsaved local copy', () => {
		const o = options();
		const writer = openBaseOverlay({ ...o, initialize: true, maxBytes: 8 });
		const peer = openBaseOverlay(o);
		writer.doc.getText('title').insert(0, 'a long local edit');
		expect(writer.error).toBeInstanceOf(Error);
		expect(peer.doc.getText('title').toString()).toBe('Original');
		peer.doc.getText('title').insert(0, 'remote');
		expect(writer.doc.getText('title').toString()).toBe('a long local editOriginal');
		expect(o.onError).toHaveBeenCalledOnce();
		expect(() => openBaseOverlay({ ...o, maxBytes: 8 })).toThrow(/oversized/u);
		writer.destroy();
		peer.destroy();
	});

	it('rejects invalid history on arrival and on reload', () => {
		const o = options();
		const instance = openBaseOverlay({ ...o, initialize: true });
		o.room.getArray('base-overlay:v1:changes').push([new Uint8Array([255])]);
		expect(o.onError).toHaveBeenCalledOnce();
		expect(() => openBaseOverlay(o)).toThrow();
		instance.destroy();
	});

	it('refuses an incomplete checkpoint even when each update separately decodes', () => {
		const o = options();
		const writer = openBaseOverlay({ ...o, initialize: true });
		writer.doc.getText('title').insert(0, 'A');
		writer.doc.getText('title').insert(1, 'B');
		writer.destroy();
		o.room.getArray('base-overlay:v1:changes').delete(0, 1);
		expect(() => openBaseOverlay(o)).toThrow(/history/u);
	});

	it('rejects a deleted tail even when no surviving edit references it', () => {
		const o = options();
		const writer = openBaseOverlay({ ...o, initialize: true });
		writer.doc.getText('title').insert(0, 'A');
		writer.doc.getText('title').insert(1, 'B');
		o.room.getArray('base-overlay:v1:changes').delete(1, 1);
		expect(writer.error).toBeDefined();
		expect(() => openBaseOverlay({ ...o, room: copy(o.room) })).toThrow(/history/u);
		writer.destroy();
	});

	it('detects missing dependencies in either layer', () => {
		const o = options();
		const writer = openBaseOverlay({ ...o, initialize: true });
		const incomplete = copy(o.room);
		const peer = copy(o.room);
		const live = openBaseOverlay({ ...o, room: peer });
		writer.doc.getText('title').insert(0, 'A');
		const vector = Y.encodeStateVector(o.room);
		writer.doc.getText('title').insert(1, 'B');
		Y.applyUpdate(incomplete, Y.encodeStateAsUpdate(o.room, vector));
		expect(() => openBaseOverlay({ ...o, room: copy(incomplete) })).toThrow(/dependencies/u);
		const key = 'base-overlay:v1:changes';
		peer.getArray(key).push([o.room.getArray(key).get(1)]);
		expect(live.error?.message).toContain('dependencies');
		writer.destroy();
		live.destroy();
	});

	it('stops on base replacement and releases listeners exactly once', () => {
		const o = options();
		const instance = openBaseOverlay({ ...o, initialize: true });
		const destroy = vi.fn();
		instance.doc.on('destroy', destroy);
		o.room.getMap('base-overlay:v1').set('base', 'changed');
		expect(o.onError).toHaveBeenCalledOnce();
		instance.destroy();
		instance.destroy();
		expect(destroy).toHaveBeenCalledOnce();
		expect(o.room.isDestroyed).toBe(false);
	});
});
