import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { createInitialPresentationSnapshot } from '../presentation-session';
import { audienceSlideIndex, createPresenterDeckRefresh } from './presenter-deck-refresh';

beforeEach(() => void vi.useFakeTimers());
afterEach(() => void vi.useRealTimers());

const slides = (ids: string) => [...ids].map((id) => ({ id }));
const pass = (ms = 0) => vi.advanceTimersByTimeAsync(ms);

it('names a slide the audience does not have by the last one before it', () => {
	const place = (now: string, audience: string, index: number) =>
		audienceSlideIndex([...now], [...audience], index);
	expect(place('abc', 'cab', 2)).toBe(0);
	expect(place('axbc', 'abc', 1)).toBe(0);
	expect(place('abxy', 'abc', 3)).toBe(1);
	expect(place('xab', 'ab', 0)).toBe(0);
	expect(place('ab', 'abc', 9)).toBe(1);
	expect(place('', 'abc', 0)).toBe(0);
});

describe('createPresenterDeckRefresh', () => {
	function setup(more: Partial<Parameters<typeof createPresenterDeckRefresh>[0]> = {}) {
		const log: string[] = [];
		const refresh = createPresenterDeckRefresh({
			store: async (revision) => {
				log.push(`store ${revision}`);
				await new Promise((resolve) => setTimeout(resolve, 100));
				log.push(`stored ${revision}`);
				return true;
			},
			announce: (revision) => void log.push(`announce ${revision}`),
			publish: () => void log.push('publish'),
			failed: (error) => void log.push(`failed ${String(error)}`),
			...more,
		});
		const index = (slideIndex: number) => {
			const { slideIndex: at, deckRevision } = refresh.toAudience({
				...createInitialPresentationSnapshot(),
				slideIndex,
			});
			return [at, deckRevision];
		};
		return { log, refresh, index };
	}

	it('leaves the snapshot alone until the deck changes', () => {
		const { refresh } = setup();
		const snapshot = createInitialPresentationSnapshot(2);
		refresh.changed(slides('ab'), slides('a'));
		expect(refresh.toAudience(snapshot)).toBe(snapshot);
		refresh.start(Promise.resolve());
		expect(refresh.toAudience(snapshot)).toBe(snapshot);
	});

	it('counts in the deck the audience has until it says that it has the new one', async () => {
		const { log, refresh, index } = setup();
		refresh.start(Promise.resolve());
		refresh.changed(slides('abc'), slides('cab'));
		expect(index(1)).toEqual([0, 0]);
		await pass(200);
		expect(log).toEqual(['store 1', 'stored 1', 'announce 1']);
		expect(index(1)).toEqual([0, 0]);
		refresh.audienceReady(1);
		expect(log.at(-1)).toBe('publish');
		expect(index(1)).toEqual([1, 1]);
	});

	it('takes the ink along with its slide, and keeps that of a new slide back', () => {
		const { refresh } = setup();
		refresh.start(Promise.resolve());
		refresh.changed(slides('ab'), slides('xab'));
		const stroke = (slideIndex: number) => ({
			id: `s${slideIndex}`,
			slideIndex,
			tool: 'pen' as const,
			color: '#000',
			width: 1,
			points: [],
		});
		const { inkStrokes } = refresh.toAudience({
			...createInitialPresentationSnapshot(1),
			inkStrokes: [stroke(0), stroke(1), stroke(2)],
		});
		expect(inkStrokes!.map(({ id, slideIndex }) => [id, slideIndex])).toEqual([
			['s1', 0],
			['s2', 1],
		]);
	});

	it('waits for the deck the window opens with, or that would be written over the new one', async () => {
		const { log, refresh } = setup();
		let finish!: () => void;
		refresh.start(new Promise<void>((resolve) => (finish = resolve)));
		refresh.changed(slides('a'), slides('ab'));
		await pass(5_000);
		expect(log).toEqual([]);
		finish();
		await pass(200);
		expect(log).toEqual(['store 1', 'stored 1', 'announce 1']);
	});

	it('hands over several changes as one, and none that changed while it was stored', async () => {
		const { log, refresh, index } = setup();
		refresh.start(Promise.resolve());
		refresh.changed(slides('a'), slides('ab'));
		refresh.changed(slides('ab'), slides('abc'));
		await pass(50);
		refresh.changed(slides('abc'), slides('cab'));
		await pass(300);
		expect(log).toEqual(['store 2', 'stored 2', 'store 3', 'stored 3', 'announce 3']);
		expect(index(1)).toEqual([0, 0]);
		refresh.audienceReady(3);
		expect(index(1)).toEqual([1, 3]);
	});

	it('does not store the next one while the audience reads, unless it never answers', async () => {
		const { log, refresh } = setup();
		refresh.start(Promise.resolve());
		refresh.changed(slides('a'), slides('ab'));
		await pass(200);
		refresh.changed(slides('ab'), slides('abc'));
		await pass(5_000);
		expect(log).not.toContain('store 2');
		refresh.audienceReady(1);
		await pass(200);
		expect(log).toContain('announce 2');
		refresh.changed(slides('abc'), slides('abcd'));
		await pass(20_000);
		expect(log).toContain('announce 3');
	});

	it('does not count in a deck that the audience let go of for a newer one', async () => {
		const { log, refresh, index } = setup();
		refresh.start(Promise.resolve());
		refresh.changed(slides('ab'), slides('ba'));
		await pass(200);
		refresh.changed(slides('ba'), slides('cba'));
		// It took too long to answer, so the next one is announced.
		await pass(20_000);
		expect(log).toContain('announce 2');
		const before = index(1);
		refresh.audienceReady(1);
		expect(index(1)).toEqual(before);
		refresh.audienceReady(2);
		expect(index(1)).toEqual([1, 2]);
	});

	it('brings an audience page that was loaded again up to date', async () => {
		const { log, refresh, index } = setup();
		refresh.start(Promise.resolve());
		refresh.audienceLoaded();
		refresh.changed(slides('ab'), slides('ba'));
		await pass(200);
		refresh.audienceReady(1);
		log.length = 0;
		refresh.audienceLoaded();
		expect(log).toEqual(['announce 1']);
		expect(index(0)).toEqual([0, 1]);
	});

	it('goes on in the old deck when the new one cannot be stored, and tries the next', async () => {
		let isFull = true;
		const { log, refresh, index } = setup({
			store: async () => {
				await new Promise((resolve) => setTimeout(resolve, 100));
				if (isFull) throw new Error('full');
				return true;
			},
		});
		refresh.start(Promise.resolve());
		refresh.changed(slides('ab'), slides('ba'));
		await pass(200);
		expect(log).toEqual(['failed Error: full']);
		expect(index(0)).toEqual([1, 0]);
		refresh.changed(slides('ba'), slides('bca'));
		await pass(50);
		refresh.changed(slides('bca'), slides('cba'));
		await pass(60);
		isFull = false;
		await pass(200);
		expect(log).toEqual(['failed Error: full', 'failed Error: full', 'announce 3']);
	});

	it('forgets a session that ended, whatever was under way', async () => {
		const { log, refresh, index } = setup();
		refresh.start(Promise.resolve());
		refresh.changed(slides('ab'), slides('ba'));
		await pass(50);
		refresh.stop();
		await pass(20_000);
		expect(log).toEqual(['store 1', 'stored 1']);
		refresh.start(Promise.resolve());
		refresh.audienceReady(1);
		expect(index(0)).toEqual([0, undefined]);
		refresh.changed(slides('ba'), slides('b'));
		await pass(200);
		expect(log.slice(2)).toEqual(['store 1', 'stored 1', 'announce 1']);
	});
});
