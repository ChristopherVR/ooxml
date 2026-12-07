// New Slide from a layout finds its slide by id and takes the layout's
// placeholders unless the slide was edited, whatever a collaborator did to the deck meanwhile.
import * as Y from 'yjs';
import { describe, expect, it } from 'vitest';

import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import { readSlidesFromYDoc } from './collaboration-sync';
import { locateInsertedSlide, placeInsertedLayout } from './inserted-slide-layout';

interface TestSlide {
	id: string;
	rId: string;
	slideNumber: number;
	elements: { id: string }[];
	layoutPath?: string;
	layoutName?: string;
	isDirty?: boolean;
	hidden?: boolean;
	notes?: string;
}

const LAYOUT = 'ppt/slideLayouts/slideLayout1.xml';
const placeholders = [{ id: 'title' }, { id: 'subtitle' }];

function draft(id: string, slideNumber = 2): TestSlide {
	return {
		id,
		rId: '',
		slideNumber,
		elements: [],
		layoutPath: LAYOUT,
		layoutName: 'Title Slide',
	};
}

function withPlaceholders(slide: TestSlide): TestSlide {
	return { ...slide, elements: placeholders, isDirty: true };
}

describe('locateInsertedSlide', () => {
	const first: TestSlide = { id: 's1', rId: '', slideNumber: 1, elements: [] };

	it('finds the slide by id, not by where it was inserted', () => {
		const mine = draft('mine');
		const slides = [first, { ...draft('theirs') }, { ...mine }];
		expect(locateInsertedSlide(slides, mine)).toStrictEqual({ index: 2, completion: 'replace' });
	});

	it('drops obsolete artwork when a peer changes and moves the draft layout', () => {
		const mine = draft('mine');
		const peerVersion = { ...mine, layoutPath: 'ppt/slideLayouts/slideLayout2.xml' };
		const slides = [first, draft('peer'), peerVersion];
		expect(locateInsertedSlide(slides, mine)).toStrictEqual({ index: 2, completion: 'none' });
		expect(placeInsertedLayout(slides, mine, withPlaceholders(mine)).slides).toBe(slides);
	});

	it('replaces the very draft object, as before', () => {
		const mine = draft('mine');
		expect(locateInsertedSlide([first, mine], mine)).toStrictEqual({
			index: 1,
			completion: 'replace',
		});
	});

	it('replaces a draft that only another slide number or a dirty mark separates', () => {
		const mine = draft('mine', 2);
		const rebuilt = { ...mine, slideNumber: 3, isDirty: true };
		expect(locateInsertedSlide([first, rebuilt], mine).completion).toBe('replace');
	});

	it.each([
		['an element', { elements: [{ id: 'typed' }] }],
		['a hidden mark', { hidden: true }],
		['notes', { notes: 'speaker notes' }],
	])('keeps %s the slide gained meanwhile and takes only the artwork', (_name, edit) => {
		const mine = draft('mine');
		expect(locateInsertedSlide([first, { ...mine, ...edit }], mine)).toStrictEqual({
			index: 1,
			completion: 'artwork',
		});
	});

	it('does nothing once the slide is gone', () => {
		expect(locateInsertedSlide([first], draft('mine'))).toStrictEqual({
			index: -1,
			completion: 'none',
		});
	});
});

describe('placeInsertedLayout', () => {
	const first: TestSlide = { id: 's1', rId: '', slideNumber: 1, elements: [] };

	it('puts the re-mapped slide at the found index and keeps the slide number it has now', () => {
		const mine = draft('mine', 2);
		const theirs = draft('theirs', 2);
		const current = [first, theirs, { ...mine, slideNumber: 3 }];
		const placed = placeInsertedLayout(current, mine, withPlaceholders(mine));
		expect(placed.completion).toBe('replace');
		expect(placed.slides.map((slide) => slide.id)).toStrictEqual(['s1', 'theirs', 'mine']);
		expect(placed.slides[2]!.elements).toStrictEqual(placeholders);
		expect(placed.slides[2]!.slideNumber).toBe(3);
		expect(placed.slides[1]).toBe(theirs);
	});

	it('hands back the same array when nothing is replaced', () => {
		const mine = draft('mine');
		const edited = { ...mine, elements: [{ id: 'typed' }] };
		const current = [first, edited];
		expect(placeInsertedLayout(current, mine, withPlaceholders(mine)).slides).toBe(current);
		expect(placeInsertedLayout([first], mine, withPlaceholders(mine)).slides).toHaveLength(1);
	});
});

describe('two peers insert after the same slide while the layout loads (real Yjs)', () => {
	const factories = {
		createMap: () => new Y.Map(),
		createArray: () => new Y.Array(),
		createText: () => new Y.Text(),
	} as never;

	function connect(): { a: Y.Doc; b: Y.Doc; exchange: () => void } {
		const a = new Y.Doc();
		const b = new Y.Doc();
		const exchange = (): void => {
			Y.applyUpdate(b, Y.encodeStateAsUpdate(a, Y.encodeStateVector(b)), 'remote');
			Y.applyUpdate(a, Y.encodeStateAsUpdate(b, Y.encodeStateVector(a)), 'remote');
		};
		return { a, b, exchange };
	}

	it('gives each peer its own placeholders, on its own slide, in the converged deck', () => {
		const { a, b, exchange } = connect();
		const first: TestSlide = { id: 's1', rId: '', slideNumber: 1, elements: [] };
		reconcileSlidesInYDoc([first] as never, a, factories);
		exchange();

		const mineA = draft('slide-a');
		const mineB = draft('slide-b');
		reconcileSlidesInYDoc([first, mineA] as never, a, factories);
		reconcileSlidesInYDoc([first, mineB] as never, b, factories);
		exchange();

		for (const [doc, mine, other] of [
			[a, mineA, mineB],
			[b, mineB, mineA],
		] as const) {
			const converged = readSlidesFromYDoc(doc as never) as unknown as TestSlide[];
			expect(converged.map((slide) => slide.id).sort()).toStrictEqual(['s1', 'slide-a', 'slide-b']);
			// The read built new objects, and one of the new slides may now sit at the other's index.
			expect(converged.includes(mine)).toBe(false);
			const placed = placeInsertedLayout(converged, mine, withPlaceholders(mine));
			expect(placed.completion).toBe('replace');
			const own = placed.slides.find((slide) => slide.id === mine.id)!;
			const theirs = placed.slides.find((slide) => slide.id === other.id)!;
			expect(own.elements).toStrictEqual(placeholders);
			expect(theirs.elements).toStrictEqual([]);
		}
	});
});
