import { describe, expect, it } from 'vitest';

import type { TextSegment } from '../core/types/text';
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
				textStyle: { fontFamily: 'Arial', fontSize: 20 },
			},
		],
	};
}

const tspans = (svg: string) =>
	[...svg.matchAll(/<tspan([^>]*)>([^<]*)<\/tspan>/gu)].map(([, attributes, text]) => ({
		text,
		size: /font-size="([^"]*)"/u.exec(attributes ?? '')?.[1],
	}));

describe('svgExporter caps', () => {
	it('draws small caps lowercase letters as capitals at 0.8 of the size, as PowerPoint does', () => {
		const svg = SvgExporter.exportSlide(
			slideWith([{ text: 'Alorem 1x', style: { textCaps: 'small', fontSize: 30 } }]),
			960,
			540,
		);
		expect(tspans(svg)).toEqual([
			{ text: 'A', size: '30' },
			{ text: 'LOREM', size: '24' },
			{ text: ' 1', size: '30' },
			{ text: 'X', size: '24' },
		]);
		expect(svg).not.toContain('small-caps');
	});

	it('takes the body size for a small caps run that names none', () => {
		const svg = SvgExporter.exportSlide(
			slideWith([{ text: 'ab', style: { textCaps: 'small' } }]),
			960,
			540,
		);
		expect(tspans(svg)).toEqual([{ text: 'AB', size: '16' }]);
	});

	it('draws All caps in capitals', () => {
		const svg = SvgExporter.exportSlide(
			slideWith([{ text: 'Shout', style: { textCaps: 'all' } }]),
			960,
			540,
		);
		expect(tspans(svg).map((span) => span.text)).toEqual(['SHOUT']);
	});
});
