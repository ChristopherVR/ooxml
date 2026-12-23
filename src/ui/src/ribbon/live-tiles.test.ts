// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { LiveTiles } from './live-tiles';

let seen: ((entries: Partial<IntersectionObserverEntry>[]) => void) | undefined;
const observed = new Set<Element>();
class FakeObserver {
	constructor(callback: IntersectionObserverCallback) {
		seen = (entries) =>
			callback(entries as IntersectionObserverEntry[], this as unknown as IntersectionObserver);
	}
	observe(element: Element) {
		observed.add(element);
	}
	unobserve(element: Element) {
		observed.delete(element);
	}
	disconnect() {
		observed.clear();
	}
}
beforeEach(() => {
	vi.useFakeTimers();
	vi.stubGlobal('IntersectionObserver', FakeObserver);
	vi.stubGlobal('requestIdleCallback', undefined);
});
afterEach(() => {
	vi.useRealTimers();
	vi.unstubAllGlobals();
	observed.clear();
	seen = undefined;
});

const tile = (svg: string | undefined) => ({
	element: document.createElement('button'),
	draw: vi.fn(() => svg),
});

describe('LiveTiles', () => {
	it('draws only what is in view, one tile at a time, and only once', () => {
		const changed = vi.fn();
		const live = new LiveTiles(changed);
		const tiles = [tile('<svg/>'), tile('<svg/>'), tile('<svg/>')] as const;
		live.show(tiles);
		vi.runAllTimers();
		expect(tiles[0].draw).not.toHaveBeenCalled();
		seen!(tiles.slice(0, 2).map(({ element }) => ({ isIntersecting: true, target: element })));
		vi.advanceTimersByTime(16);
		expect(tiles[0].draw).toHaveBeenCalledTimes(1);
		expect(tiles[1].draw).not.toHaveBeenCalled();
		vi.runAllTimers();
		live.show(tiles);
		vi.runAllTimers();
		expect(tiles.map(({ draw }) => draw.mock.calls.length)).toEqual([1, 1, 0]);
		expect(changed).toHaveBeenCalledTimes(2);
		expect(live.svg(tiles[0].draw)).toBe('<svg/>');
		expect(live.svg(tiles[2].draw)).toBeUndefined();
		live.stop();
	});

	it('keeps the stand-in of a tile that cannot be drawn, without trying again', () => {
		const live = new LiveTiles(() => undefined);
		const broken = tile(undefined);
		broken.draw.mockImplementation(() => {
			throw new Error('no');
		});
		live.show([broken]);
		seen!([{ isIntersecting: true, target: broken.element }]);
		vi.runAllTimers();
		live.show([broken]);
		expect(observed.size).toBe(0);
		expect(broken.draw).toHaveBeenCalledTimes(1);
		expect(live.svg(broken.draw)).toBeUndefined();
	});

	it('draws nothing after it is stopped', () => {
		const live = new LiveTiles(() => undefined);
		const one = tile('<svg/>');
		live.show([one]);
		seen!([{ isIntersecting: true, target: one.element }]);
		live.stop();
		vi.runAllTimers();
		expect(one.draw).not.toHaveBeenCalled();
	});
});
