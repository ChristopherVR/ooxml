import { describe, expect, it } from 'vitest';
import { drawingKey, inlineSourceLookup } from './inline-source';
import type { InlineImage, TextRun } from './model';

const drawing = (offsetXPx: number): InlineImage => ({
	...{ relId: '', partName: '', contentType: 'application/octet-stream' },
	...{ widthPx: 100, heightPx: 40, anchored: true, vmlFloat: true },
	placement: { relativeFrom: 'column', relativeFromV: 'paragraph', offsetXPx, wrap: 'none' },
	unsupported: 'Legacy VML drawing',
});
/** The same drawing with its values in another order, as an editor gives it back. */
const reordered = (image: InlineImage): InlineImage =>
	Object.fromEntries(Object.entries(image).reverse()) as unknown as InlineImage;
const run = (image: InlineImage): TextRun => ({ text: '', image });

describe('inlineSourceLookup', () => {
	it('finds each drawing again after text was typed before them', () => {
		const base = [run(drawing(1)), run(drawing(2)), run(drawing(3))];
		const runs = [{ text: 'x' }, ...base.map(({ image }) => run(reordered(image!)))];
		const sourceOf = inlineSourceLookup(runs, base);
		expect([1, 2, 3].map(sourceOf)).toEqual([0, 1, 2]);
	});

	it('takes a value that is undefined for one that is not there', () => {
		const loose = { ...drawing(1), title: undefined } as unknown as InlineImage;
		expect(drawingKey(loose)).toBe(drawingKey(drawing(1)));
	});

	it('tells drawings apart whatever the order of their values', () => {
		expect(drawingKey(reordered(drawing(1)))).toBe(drawingKey(drawing(1)));
		expect(drawingKey(drawing(2))).not.toBe(drawingKey(drawing(1)));
	});
});
