// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import { createFakeMeasurer } from 'ooxml-core/docx/layout';
import { signedTwips } from 'ooxml-core/docx';
import { scaledSegments } from './run-scale';

const measurer = createFakeMeasurer({ charWidthFactor: 0.5 });
const css = (text: string, scale: number, spacing = 0) => {
	const segment = scaledSegments(
		text,
		{ textScalePercent: scale, fontSize: 12, characterSpacingTwips: signedTwips(spacing) },
		'Courier New',
		measurer,
	)[0]!;
	const span = document.createElement('span');
	span.style.cssText = segment.css;
	return span.style;
};
describe('continuous text scaling', () => {
	it('reserves glyph scale plus spacing after scale', () => {
		expect(css('MMMM', 200, 30).marginRight).toBe('36px');
		expect(css('MMMM', 50, 30).marginRight).toBe('-24px');
		expect(css('MMMM', 200, 30).letterSpacing).toBe('1px');
	});
	it('draws zero scale at natural width, as Word does (#348)', () => {
		expect(
			scaledSegments('MMMM', { textScalePercent: 0, fontSize: 12 }, 'Courier New', measurer),
		).toEqual([]);
	});
	it('clamps severely condensed advances without creating positive layout space', () => {
		expect(css('MMMM', 50, -600).marginRight).toBe('0px');
	});
	it('keeps combining marks and emoji intact and retains UTF-16 source offsets', () => {
		const text = 'あ\u3099👩‍💻 text';
		const segments = scaledSegments(text, { textScalePercent: 125 }, undefined, measurer);
		expect(segments.map((segment) => text.slice(segment.from, segment.to))).toEqual([
			'あ\u3099',
			'👩‍💻',
			' ',
			'text',
		]);
		expect(segments[1]!.from).toBe(2);
		expect(segments[2]!.from).toBe(7);
	});
	it('leaves tabs and line breaks native and does not decorate neutral scale', () => {
		const text = 'one\ttwo\nthree';
		expect(
			scaledSegments(text, { textScalePercent: 200 }, undefined, measurer).map((segment) =>
				text.slice(segment.from, segment.to),
			),
		).toEqual(['one', 'two', 'three']);
		expect(scaledSegments(text, { textScalePercent: 100 }, undefined, measurer)).toEqual([]);
	});
});

describe('continuous text scaling of small caps (#450)', () => {
	it('reserves the advance of the small-caps width, not the full capitals', () => {
		// A word is measured with the small-caps flag, as the layout measures it, so the lowercase
		// letters count at their reduced size.
		const seen: boolean[] = [];
		const small = {
			...measurer,
			widthOf: (text: string, font: Parameters<typeof measurer.widthOf>[1]) => {
				seen.push(font.smallCaps === true);
				return measurer.widthOf(text, font) * (font.smallCaps ? 0.8 : 1);
			},
		};
		const [segment] = scaledSegments(
			'Word',
			{ textScalePercent: 150, fontSize: 12, smallCaps: true },
			'Courier New',
			small,
		);
		expect(seen).toEqual([true]);
		// 4 characters at 0.5 em of 16 px, 0.8 for small caps: 25.6 px; scaled by 1.5 it is 38.4.
		const span = document.createElement('span');
		span.style.cssText = segment!.css;
		expect(span.style.transform).toBe('scaleX(1.5)');
		expect(parseFloat(span.style.marginRight)).toBeCloseTo(25.6 * 0.5, 5);
	});
});
