import { describe, expect, it } from 'vitest';

import type { BulletInfo, TextSegment } from '../core/types/text';
import type { PptxSlide } from '../core/types/presentation';
import { SvgExporter } from './SvgExporter';

function slideWith(segments: TextSegment[]): PptxSlide {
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
				textStyle: { fontFamily: 'Calibri', fontSize: 24 },
			},
		],
	};
}

/** The marker the loader writes: the default run style at the first run's size. */
const marker = (bulletInfo: BulletInfo, text = '• '): TextSegment => ({
	text,
	style: { fontFamily: 'Calibri', fontSize: 24, color: '#000000' },
	bulletInfo,
});

const run = (text = 'Item'): TextSegment => ({
	text,
	style: { fontFamily: 'Georgia', fontSize: 24, color: '#336699' },
});

/** The attributes and text of every tspan of the exported slide. */
function tspans(segments: TextSegment[]) {
	const svg = SvgExporter.exportSlide(slideWith(segments), 960, 540);
	return [...svg.matchAll(/<tspan([^>]*)>([^<]*)<\/tspan>/gu)].map(([, attributes = '', text]) => ({
		text,
		size: /font-size="([^"]*)"/u.exec(attributes)?.[1],
		fill: /fill="([^"]*)"/u.exec(attributes)?.[1],
		family: /font-family="([^"]*)"/u.exec(attributes)?.[1],
	}));
}

describe('svgExporter bullet markers', () => {
	it('draws a bullet at its own percentage of the first run size', () => {
		expect(tspans([marker({ char: '•', sizePercent: 50 }), run()])[0]?.size).toBe('12');
	});

	it('draws a bullet at its own point size, converted to px', () => {
		expect(tspans([marker({ char: '•', sizePts: 9 }), run()])[0]?.size).toBe('12');
	});

	it('draws a bullet in its own colour', () => {
		expect(tspans([marker({ char: '•', color: '#ff0000' }), run()])[0]?.fill).toBe('#ff0000');
	});

	it('draws a bullet in the first run colour when it follows the text', () => {
		const inherit = tspans([marker({ char: '•', colorInherit: true }), run()])[0];
		const unset = tspans([marker({ char: '•' }), run()])[0];
		expect(inherit?.fill).toBe('#336699');
		expect(unset?.fill).toBe('#336699');
	});

	it('draws a bullet in its own typeface, or the first run typeface when it follows the text', () => {
		expect(tspans([marker({ char: '•', fontFamily: 'Arial' }), run()])[0]?.family).toBe('Arial');
		expect(tspans([marker({ char: '•', fontInherit: true }), run()])[0]?.family).toBe('Georgia');
	});

	it('styles an auto-numbered marker the same way', () => {
		const numbered = marker(
			{ autoNumType: 'arabicPeriod', sizePercent: 50, color: '#00ff00' },
			'1. ',
		);
		const first = tspans([numbered, run()])[0];
		expect(first).toMatchObject({ text: '1. ', size: '12', fill: '#00ff00' });
	});

	it('leaves the text runs alone', () => {
		const runs = tspans([marker({ char: '•', sizePercent: 50, color: '#ff0000' }), run()]);
		expect(runs[1]).toMatchObject({ text: 'Item', fill: '#336699', size: undefined });
	});
});

describe('svgExporter a:buSzPts against PowerPoint 16', () => {
	// scripts/office/pptx/record-pptx-bullet-size.ps1: a 20 pt a:buSzPts bullet is drawn at 20.04 pt, before
	// 12 pt and before 32 pt text alike. The model's run sizes are px (96 per inch: 12 pt is 16
	// and 32 pt is 42.667), so 20 pt is 26.667 px.
	it.each([
		['12 pt', 16],
		['32 pt', 128 / 3],
	])('draws the 20 pt bullet at 20 pt before %s text', (_label, runPx) => {
		const text: TextSegment = {
			text: 'Text',
			style: { fontFamily: 'Arial', fontSize: runPx, color: '#000000' },
		};
		const first = tspans([marker({ char: '•', sizePts: 20 }), text])[0];
		expect(Number(first?.size) * 0.75).toBeCloseTo(20, 1);
	});
});
