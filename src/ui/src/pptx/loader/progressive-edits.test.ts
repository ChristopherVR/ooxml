import { duplicateSlide } from 'ooxml-core/pptx';
import type { PptxSlide } from 'ooxml-core/pptx';
import { expect, it } from 'vitest';

import { pendingSlide } from '../render/controller/progressive-deck-controller';
import { decodeEdits, encodeEdits } from './progressive-edits';

const positions = [1, 2, 3].map((i) => ({ rId: `rId${i}`, slideId: String(255 + i) }));
const source = {
	version: 'open-a',
	width: 960,
	height: 540,
	outline: { settings: {}, slides: positions },
};
const pending = positions.map((ids, index) => pendingSlide(index, ids));
const original: PptxSlide = {
	...positions[0]!,
	id: 'ppt/slides/slide1.xml',
	slideNumber: 1,
	elements: [],
};
const arrived = new Map([[0, original]]);
const edited = { ...original, notes: 'changed' };
const slides = [edited, ...pending.slice(1)];

it('remembers moves, explicit deletions, new slides and sections without serializing empty stand-ins', () => {
	const added = { id: 'new', rId: '', slideNumber: 3, elements: [], notes: 'new slide' };
	const copy = {
		slides: [{ ...pending[2]!, sectionId: 's', sectionName: 'Later' }, edited, added],
		settings: {
			coreProperties: { title: 'Now' },
			presentationPassword: 'secret',
			fileName: 'other.pptx',
		},
	};
	const encoded = encodeEdits(source, arrived, copy)!;
	expect(encoded).not.toContain('secret');
	expect(encoded).not.toContain('other.pptx');
	expect(encoded).not.toContain('pptx-pending-slide');
	const draft = decodeEdits(source, encoded)!;
	expect(draft.settings.coreProperties?.title).toBe('Now');
	expect(draft.apply(pending)).toMatchObject([
		{ id: pending[2]!.id, slideNumber: 1, sectionName: 'Later' },
		{ id: original.id, notes: 'changed', slideNumber: 2 },
		{ id: 'new', notes: 'new slide', slideNumber: 3 },
	]);
	// A refresh before the edited original re-arrives must keep the same mapping.
	const next = encodeEdits(source, new Map(), {
		slides: draft.apply(pending),
		settings: draft.settings,
	})!;
	expect(JSON.parse(next).removed).toEqual([1]);
	expect(JSON.parse(next).order[1].index).toBe(0);
});

it('restores a copy independently even if the original was removed before refresh', () => {
	// The new relationship and inherited slide id both collide with original slots.
	const copy = duplicateSlide(edited, 2);
	expect(copy.rId).toBe(positions[2]!.rId);
	expect(copy.slideId).toBe(original.slideId);
	const encoded = encodeEdits(source, arrived, {
		slides: [copy, ...pending.slice(1)],
		settings: {},
	})!;
	const reopened = decodeEdits(source, encoded)!.apply(pending);
	expect(reopened[0]).toMatchObject({
		id: copy.id,
		sourceSlideId: original.id,
		notes: 'changed',
	});
	expect(copy.rId).toBe(positions[2]!.rId);
	expect(copy.slideId).toBe(original.slideId);
	const again = encodeEdits(source, new Map(), { slides: reopened, settings: {} })!;
	expect(JSON.parse(again).removed).toEqual([0]);
	expect(decodeEdits(source, again)!.apply(pending)).toEqual(reopened);
});

it('refuses to write duplicated, unmapped or modified placeholders', () => {
	for (const slide of [
		pending[1]!,
		pendingSlide(8),
		{ ...pending[2]!, notes: 'edit' },
		{ ...pending[2]!, rId: 'wrong' },
	]) {
		expect(
			encodeEdits(source, arrived, { slides: [edited, pending[1]!, slide], settings: {} }),
		).toBeUndefined();
	}
});

it('rejects malformed data and any draft that cannot account for every slide in this source', () => {
	const encoded = encodeEdits(source, arrived, { slides, settings: {} })!;
	expect(decodeEdits(source, encoded)).toBeDefined();
	expect(decodeEdits({ ...source, version: 'different' }, encoded)).toBeUndefined();
	expect(
		decodeEdits({ ...source, outline: { settings: {}, slides: positions.toReversed() } }, encoded),
	).toBeUndefined();
	expect(decodeEdits(source, '{')).toBeUndefined();
	const { order, changes } = JSON.parse(encoded);
	const corrupt = [
		{ order: order.slice(0, 2) },
		{ order: [order[0], order[1], order[1]] },
		{ removed: [1] },
		{ order: [{ index: 0, edit: 99 }, ...order.slice(1)] },
		{ order: [{ index: null, edit: 0 }, ...order.slice(1)], removed: [0] },
		{ changes: { ...changes, slides: [{ ...changes.slides[0], elements: undefined }] } },
		{ changes: { ...changes, slides: [{ ...changes.slides[0], slideId: 'different' }] } },
	];
	for (const invalid of corrupt) {
		expect(
			decodeEdits(source, JSON.stringify({ ...JSON.parse(encoded), ...invalid })),
		).toBeUndefined();
	}
});
