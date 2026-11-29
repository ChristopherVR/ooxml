import type { PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it } from 'vitest';

import { exportSlideToSvg, exportSlideToSvgBlob } from './export-svg';

// A Wingdings check mark: the exporter draws it as a Unicode character in the bundled symbol
// face, which a file only has when the face's rule travels with it.
const slide: PptxSlide = {
	id: 'slide-1',
	rId: 'rId1',
	slideNumber: 1,
	elements: [
		{
			type: 'text',
			id: 'text-1',
			x: 0,
			y: 0,
			width: 400,
			height: 100,
			text: 'ü',
			textSegments: [{ text: 'ü', style: { fontFamily: 'Wingdings' } }],
			textStyle: { fontFamily: 'Calibri', fontSize: 24 },
		},
	],
};

const rules = (svg: string) => svg.match(/@font-face/gu)?.length ?? 0;

describe('SVG file symbol face', () => {
	it('embeds the bundled symbol face in a downloaded slide that names it, and only there', async () => {
		const string = exportSlideToSvg(slide, 960, 540);
		expect(string).toContain('OOXML Noto Symbols');
		expect(rules(string), 'the string export stays as the core wrote it').toBe(0);

		const file = await exportSlideToSvgBlob(slide, 960, 540).text();
		expect(rules(file)).toBe(1);
		expect(file).toContain('src: url("data:font/woff2;base64,');
	});

	it('can leave the face out', async () => {
		const file = await exportSlideToSvgBlob(slide, 960, 540, { embedSymbolFallback: false }).text();
		expect(rules(file)).toBe(0);
	});
});
