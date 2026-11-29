import { describe, expect, it } from 'vitest';

import type { TextSegment } from '../core/types/text';
import type { PptxSlide } from '../core/types/presentation';
import { SYMBOL_FALLBACK_FAMILY } from '../../text/symbol-fallback';
import { SvgExporter } from './SvgExporter';

/** One text box with `segments`, as the loader builds it (marker segments included). */
function slideWith(segments: TextSegment[], fontFamily = 'Calibri'): PptxSlide {
	return {
		id: 'slide1',
		rId: 'rId2',
		slideNumber: 1,
		elements: [
			{
				type: 'text',
				id: 'txt',
				x: 0,
				y: 0,
				width: 600,
				height: 300,
				text: segments.map((segment) => segment.text).join(''),
				textSegments: segments,
				textStyle: { fontFamily, fontSize: 24 },
			},
		],
	};
}

/** The loader's marker segment for `a:buFont typeface="Wingdings"` with `a:buChar char`. */
const wingdingsMarker = (char: string): TextSegment => ({
	text: `${char} `,
	style: { fontFamily: 'Calibri' },
	bulletInfo: { char, fontFamily: 'Wingdings', ownedByParagraph: true },
});

const tspans = (svg: string) =>
	[...svg.matchAll(/<tspan([^>]*)>([^<]*)<\/tspan>/gu)].map(([, attributes, text]) => ({
		text,
		family: /font-family="([^"]*)"/u.exec(attributes ?? '')?.[1]?.replaceAll('&quot;', '"'),
	}));

const fallback = `"${SYMBOL_FALLBACK_FAMILY}"`;

describe('svgExporter symbol-font text', () => {
	it('draws a Wingdings bullet as its Unicode square in the paragraph font and the fallback', () => {
		const svg = SvgExporter.exportSlide(
			slideWith([
				wingdingsMarker('§'),
				{ text: 'Square', style: { fontFamily: 'Georgia' } },
				{ text: '\n', style: {}, isParagraphBreak: true },
				wingdingsMarker('ü'),
				{ text: 'Check', style: { fontFamily: 'Georgia' } },
			]),
			960,
			540,
		);
		const runs = tspans(svg);
		expect(runs[0]).toEqual({ text: '▪ ', family: `Georgia, ${fallback}` });
		expect(runs[2]).toEqual({ text: '✔ ', family: `Georgia, ${fallback}` });
		expect(svg).not.toContain('§');
		expect(svg).not.toContain('ü');
	});

	it('keeps a Wingdings marker already in Unicode in Wingdings, with the fallback after it', () => {
		const svg = SvgExporter.exportSlide(
			slideWith([wingdingsMarker('✔'), { text: 'Done', style: { fontFamily: 'Georgia' } }]),
			960,
			540,
		);
		expect(tspans(svg)[0]).toEqual({ text: '✔ ', family: `Wingdings, ${fallback}` });
	});

	it('draws a Symbol run as Greek in the body font and the fallback', () => {
		const svg = SvgExporter.exportSlide(
			slideWith([
				{ text: 'Angle ', style: {} },
				{ text: 'abg', style: { fontFamily: 'Symbol' } },
			]),
			960,
			540,
		);
		expect(tspans(svg)[1]).toEqual({ text: 'αβγ', family: `Calibri, ${fallback}` });
	});

	it('draws a text box set wholly in Wingdings in the default font and the fallback', () => {
		const svg = SvgExporter.exportSlide(
			slideWith([{ text: 'J', style: {} }], 'Wingdings'),
			960,
			540,
		);
		expect(tspans(svg)[0]).toEqual({ text: '☺', family: `Arial, ${fallback}` });
	});

	it('names no fallback family on a slide without symbol-font text', () => {
		const svg = SvgExporter.exportSlide(
			slideWith([{ text: 'Plain', style: { fontFamily: 'Georgia' } }]),
			960,
			540,
		);
		expect(svg).not.toContain(SYMBOL_FALLBACK_FAMILY);
	});
});

describe('svgExporter a:sym runs', () => {
	// The Wingdings check mark as the loader reads `a:sym typeface="Wingdings"` text: a private-use
	// code, which the screen draws in the run's `a:sym` face and no other.
	const check = '';

	it('draws the symbol-range characters of a run in its a:sym face and the fallback', () => {
		const svg = SvgExporter.exportSlide(
			slideWith([
				{ text: `Done ${check} now`, style: { fontFamily: 'Georgia', symbolFont: 'Wingdings' } },
			]),
			960,
			540,
		);
		expect(tspans(svg)).toEqual([
			{ text: 'Done ', family: 'Georgia' },
			{ text: '✔ ', family: `Calibri, ${fallback}` },
			{ text: 'now', family: 'Georgia' },
		]);
	});

	it('uses the text body a:sym face for a run that names none', () => {
		const slide = slideWith([{ text: `A${check}`, style: {} }]);
		const [element] = slide.elements;
		if (element?.type === 'text') {
			element.textStyle = { fontFamily: 'Calibri', fontSize: 24, symbolFont: 'Wingdings' };
		}
		const runs = tspans(SvgExporter.exportSlide(slide, 960, 540));
		expect(runs.map((run) => run.text)).toEqual(['A', '✔']);
		expect(runs[1]?.family).toContain(fallback);
	});

	it('draws a symbol-range character in a Unicode a:sym face as that face', () => {
		const svg = SvgExporter.exportSlide(
			slideWith([
				{ text: 'x → y', style: { fontFamily: 'Georgia', symbolFont: 'Segoe UI Symbol' } },
			]),
			960,
			540,
		);
		const runs = tspans(svg);
		expect(runs.map((run) => run.text)).toEqual(['x ', '→ ', 'y']);
		expect(runs[1]?.family).toMatch(/^"Segoe UI Symbol"/u);
	});

	it('leaves a run without an a:sym face in one piece', () => {
		const svg = SvgExporter.exportSlide(
			slideWith([{ text: `A${check}B`, style: { fontFamily: 'Georgia' } }]),
			960,
			540,
		);
		expect(tspans(svg)).toHaveLength(1);
	});
});
