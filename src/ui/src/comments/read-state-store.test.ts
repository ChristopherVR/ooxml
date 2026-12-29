// @vitest-environment node
import { IDBFactory, IDBKeyRange } from 'fake-indexeddb';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { createCommentReadStore as createSuiteStore } from '../suite/comment-read-store';
import { COMMENT_READ_DAYS, COMMENT_READ_LIMIT } from './read-state';
import { createCommentReadStore, createMemoryCommentReadStore } from './read-state-store';

const name = 'comment-read-test';
const day = 86_400_000;
const start = Date.parse('2026-12-26T12:00:00Z');

beforeEach(() => {
	vi.stubGlobal('indexedDB', new IDBFactory());
	vi.stubGlobal('IDBKeyRange', IDBKeyRange);
});
afterEach(() => vi.unstubAllGlobals());

/** Everything the database holds. */
const records = () =>
	new Promise<Map<unknown, unknown>>((resolve, reject) => {
		const request = indexedDB.open(name);
		request.onerror = () => reject(request.error);
		request.onsuccess = () => {
			const db = request.result;
			const found = new Map<unknown, unknown>();
			const cursor = db.transaction('read').objectStore('read').openCursor();
			cursor.onsuccess = () => {
				if (!cursor.result) {
					db.close();
					resolve(found);
					return;
				}
				found.set(cursor.result.key, cursor.result.value);
				cursor.result.continue();
			};
		};
	});

describe('createCommentReadStore', () => {
	it('remembers across connections, and keeps only the key and the day', async () => {
		await createCommentReadStore(name, () => start).markRead(['a', 'b']);
		expect(await createCommentReadStore(name, () => start).read(['a', 'c', 'b'])).toEqual([
			'a',
			'b',
		]);
		const today = Math.floor(start / day);
		expect(await records()).toEqual(
			new Map([
				['a', { day: today }],
				['b', { day: today }],
			]),
		);
	});

	it('drops a record that was not seen for 180 days, and renews one that was', async () => {
		let now = start;
		const store = createCommentReadStore(name, () => now);
		await store.markRead(['opened-again', 'forgotten']);
		now = start + 100 * day;
		expect(await store.read(['opened-again'])).toEqual(['opened-again']);
		now = start + (COMMENT_READ_DAYS + 1) * day;
		expect(await store.read(['opened-again', 'forgotten'])).toEqual(['opened-again']);
		expect([...(await records()).keys()]).toEqual(['opened-again']);
	});

	it('keeps the most recently seen up to its limit', async () => {
		let now = start;
		const store = createCommentReadStore(name, () => now);
		await store.markRead(['oldest']);
		now += day;
		await store.markRead(Array.from({ length: COMMENT_READ_LIMIT }, (_, index) => `k${index}`));
		expect(await store.read(['oldest', 'k0', `k${COMMENT_READ_LIMIT - 1}`])).toEqual([
			'k0',
			`k${COMMENT_READ_LIMIT - 1}`,
		]);
		expect((await records()).size).toBe(COMMENT_READ_LIMIT);
	});

	it('keeps every record in date when many expire as many come in', async () => {
		let now = start;
		const store = createCommentReadStore(name, () => now);
		const keys = (prefix: string, length: number) =>
			Array.from({ length }, (_, index) => `${prefix}${index}`);
		await store.markRead(keys('expired', 2000));
		now += (COMMENT_READ_DAYS - 1) * day;
		await store.markRead(keys('kept', COMMENT_READ_LIMIT - 2000));
		now += 2 * day;
		await store.markRead(keys('new', 2000));
		expect((await records()).size).toBe(COMMENT_READ_LIMIT);
	});

	it('clears everything, and works again after the database was deleted', async () => {
		const store = createCommentReadStore(name, () => start);
		await store.markRead(['a']);
		await store.clear();
		expect(await store.read(['a'])).toEqual([]);
		await new Promise<void>((resolve, reject) => {
			const request = indexedDB.deleteDatabase(name);
			request.onsuccess = () => resolve();
			request.onerror = () => reject(request.error);
		});
		await store.markRead(['b']);
		expect(await store.read(['a', 'b'])).toEqual(['b']);
	});

	it('lasts for the page where storage is blocked', async () => {
		vi.stubGlobal('indexedDB', {
			open() {
				throw new DOMException('Denied', 'SecurityError');
			},
		});
		const store = createCommentReadStore(name);
		await store.markRead(['a']);
		expect(await store.read(['a', 'b'])).toEqual(['a']);
		await store.clear();
		expect(await store.read(['a'])).toEqual([]);
	});

	it.each([
		['the store', createCommentReadStore],
		['the suite store', createSuiteStore],
	])('tells other windows what was read, through %s', async (_, create) => {
		const heard = vi.fn();
		const stop = create(name).subscribe!(heard);
		// The suite's store downloads before it listens.
		await create(name).read([]);
		await create(name).markRead(['a', 'b']);
		await vi.waitFor(() => expect(heard).toHaveBeenCalledWith(['a', 'b']));
		stop();
		heard.mockClear();
		await create(name).markRead(['c']);
		await new Promise((resolve) => setTimeout(resolve, 50));
		expect(heard).not.toHaveBeenCalled();
	});

	it('is what the suite opens per profile', async () => {
		await createSuiteStore(`${name}-one`).markRead(['a']);
		expect(await createSuiteStore(`${name}-one`).read(['a'])).toEqual(['a']);
		expect(await createSuiteStore(`${name}-two`).read(['a'])).toEqual([]);
	});
});

it('bounds what is kept in memory too', async () => {
	const store = createMemoryCommentReadStore();
	await store.markRead(['old', 'seen-again']);
	await store.markRead([
		'seen-again',
		...Array.from({ length: COMMENT_READ_LIMIT - 1 }, (_, index) => `k${index}`),
	]);
	expect(await store.read(['old', 'seen-again'])).toEqual(['seen-again']);
});
