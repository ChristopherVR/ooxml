import type { LayoutFloatBox, LayoutPageBox } from './result';
import {
	belowOwnAnchorTop,
	sameExclusions,
	wrapExclusions,
	wrapsText,
	type Exclusion,
} from './wrap';

interface DrawnWrap {
	pageIndex: number;
	box: LayoutFloatBox;
}

/** Bound `settleAroundPinnedWraps`: at most two pictures pinned, three passes for each. */
const FLOAT_PIN_ROUNDS = 2;
const FLOAT_PIN_PASSES = 3;

const drawingKey = (box: LayoutFloatBox) => `${box.blockId}\u0000${box.index}`;

/** A picture whose wrap the next pass takes as it is (not moved with its anchor, `section-flow.ts`). */
function pinnable(box: LayoutFloatBox, flowedWraps: WeakSet<LayoutFloatBox>): boolean {
	return wrapsText(box) && !box.inCell && !flowedWraps.has(box) && !belowOwnAnchorTop(box);
}

const samePlace = (a: DrawnWrap, b: DrawnWrap) =>
	a.pageIndex === b.pageIndex &&
	Math.round(a.box.xPx) === Math.round(b.box.xPx) &&
	Math.round(a.box.yPx) === Math.round(b.box.yPx) &&
	Math.round(a.box.widthPx) === Math.round(b.box.widthPx) &&
	Math.round(a.box.heightPx) === Math.round(b.box.heightPx);

/**
 * Where the latest float pass drew each wrapped picture, and where the text of that pass left room
 * for it: the places drawn by the pass before, or both places of a picture that alternates when the
 * pass is laid out around their union (#699).
 */
export class WrapPlaces {
	#around = new Map<string, DrawnWrap[]>();
	#drawn = new Map<string, DrawnWrap>();

	/** Starts a pass laid out around the latest drawn places, or around their union with the last. */
	next(union: boolean): void {
		const around = new Map<string, DrawnWrap[]>();
		for (const [key, place] of this.#drawn) around.set(key, [place]);
		if (union)
			for (const [key, places] of this.#around)
				around.set(key, [...(around.get(key) ?? []), ...places]);
		this.#around = around;
	}

	/** Records where `pages` draw their pictures, before another pass can reassign their floats. */
	observe(pages: readonly LayoutPageBox[], flowedWraps: WeakSet<LayoutFloatBox>): void {
		this.#drawn = new Map();
		for (const page of pages)
			for (const box of page.floats ?? [])
				if (pinnable(box, flowedWraps))
					this.#drawn.set(drawingKey(box), { pageIndex: page.index, box });
	}

	/**
	 * The earliest picture, but for `pinned`, not drawn where its text left room, with the earliest
	 * of those places: a picture that pushes its own anchor paragraph to the next page stays put.
	 */
	firstMoved(pinned: ReadonlyMap<string, DrawnWrap>): [string, DrawnWrap] | undefined {
		let first: [string, DrawnWrap] | undefined;
		let firstPage = Infinity;
		for (const [key, place] of this.#drawn) {
			const around = this.#around.get(key);
			if (pinned.has(key) || !around?.length || around.some((room) => samePlace(room, place)))
				continue;
			const pin = around.reduce((a, b) => (b.pageIndex < a.pageIndex ? b : a));
			const page = Math.min(pin.pageIndex, place.pageIndex);
			if (page < firstPage) {
				first = [key, pin];
				firstPage = page;
			}
		}
		return first;
	}
}

/**
 * `pages` with each pinned picture drawn at its pin. `undefined` when a pin's page is gone, in
 * another section, or more than `maxDistance` pages from where its anchor placed the picture.
 */
function pinWraps(
	pages: readonly LayoutPageBox[],
	pins: ReadonlyMap<string, DrawnWrap>,
	flowedWraps: WeakSet<LayoutFloatBox>,
	maxDistance = 1,
): LayoutPageBox[] | undefined {
	const positions = new Map(pages.map((page, at) => [page.index, at]));
	const floats = pages.map((page) => page.floats);
	const changed = new Set<number>();
	const placed: (DrawnWrap & { sectionIndex: number })[] = [];
	let far = false;
	for (const [at, page] of pages.entries()) {
		const list = page.floats;
		if (!list?.length) continue;
		const kept = list.filter((box) => {
			const pin = pinnable(box, flowedWraps) ? pins.get(drawingKey(box)) : undefined;
			if (!pin || samePlace(pin, { pageIndex: page.index, box })) return true;
			if (Math.abs(pin.pageIndex - page.index) > maxDistance) far = true;
			placed.push({ ...pin, sectionIndex: page.sectionIndex });
			return false;
		});
		if (kept.length !== list.length) {
			floats[at] = kept;
			changed.add(at);
		}
	}
	if (far) return undefined;
	for (const pin of placed) {
		const target = positions.get(pin.pageIndex);
		// A picture stays in its own section.
		if (target === undefined || pages[target]!.sectionIndex !== pin.sectionIndex) return undefined;
		floats[target] = [...(floats[target] ?? []), pin.box];
		changed.add(target);
	}
	return pages.map((page, at) => (changed.has(at) ? { ...page, floats: floats[at] ?? [] } : page));
}

/**
 * When the float passes stop without settling (#888), the pass they end on wraps its text around
 * where the pass before drew the pictures, and the pictures that moved since are drawn elsewhere.
 * Keeps the earliest such picture where the text left room for it, then lays the text out around
 * the pictures again until the result draws every picture where its text left room; a round that
 * does not settle pins the next moving picture too. The result can draw a pinned picture a page
 * before or after its anchor paragraph, never text through a picture or room for one drawn
 * elsewhere. `undefined` if no round settles.
 */
export function settleAroundPinnedWraps<T extends { pages: LayoutPageBox[] }>(
	last: T,
	places: WrapPlaces,
	flowedWraps: WeakSet<LayoutFloatBox>,
	/** One layout pass around `body`, after `previous`, with its pictures positioned. */
	pass: (body: Map<number, Exclusion[]>, previous: T) => T,
): T | undefined {
	const pins = new Map<string, DrawnWrap>();
	let current = last;
	for (let round = 0; round < FLOAT_PIN_ROUNDS; round++) {
		const moved = places.firstMoved(pins);
		if (!moved) return undefined;
		pins.set(...moved);
		let pages = pinWraps(current.pages, pins, flowedWraps, Infinity);
		if (!pages) return undefined;
		places.observe(pages, flowedWraps);
		for (let at = 0; at < FLOAT_PIN_PASSES; at++) {
			const body = wrapExclusions(pages, flowedWraps);
			places.next(false);
			current = pass(body, current);
			pages = pinWraps(current.pages, pins, flowedWraps);
			if (!pages) return undefined;
			places.observe(pages, flowedWraps);
			if (sameExclusions(wrapExclusions(pages, flowedWraps), body)) return { ...current, pages };
		}
	}
	return undefined;
}
