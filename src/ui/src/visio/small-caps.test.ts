import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { parseTrueType } from '../../../core/text/truetype/parse';
import type { VisioText, VisioTextRun } from 'ooxml-core/visio';
import { renderText } from './render-text';
import { measureBrowserText } from './text-layout';

// Visio 16 draws small caps (`Char.Style` bit 8) as capitals, the lowercase letters at 0.8 of the
// run's size, spaces, digits and punctuation unchanged: TEXTWIDTH of 20 pt Arial "ab cd" is 55.57 pt
// with the paragraph mark (a 5.56 pt space), and its PDF draws "Hello World ab1" with H, W, the
// spaces and 1 at 20 pt and ELLO, ORLD and AB at 16 pt (`scripts/office/visio/record-visio-small-caps.ps1`).
vi.mock('../fonts/reference-measure', () => {
	// Liberation Sans has Arial's advances.
	const font = parseTrueType(
		new Uint8Array(
			readFileSync(
				join(
					process.cwd(),
					'../core/docx/pdf-export/__fixtures__/fonts/LiberationSans-Regular.subset.ttf',
				),
			),
		),
	)!;
	return {
		createReferenceTextMeasurer: () => ({
			referencePx: 100,
			widthPerPx: (text: string) =>
				[...text].reduce(
					(sum, char) => sum + font.advance(font.glyphFor(char.codePointAt(0)!)) / font.unitsPerEm,
					0,
				),
		}),
	};
});

const run = (text: string, extra: Partial<VisioTextRun> = {}): VisioTextRun => ({
	text,
	fontFamily: 'Arial',
	fontSize: 20 / 72,
	color: '#000000',
	bold: false,
	italic: false,
	underline: false,
	textCase: 'small-caps',
	...extra,
});

afterEach(() => vi.restoreAllMocks());

describe('Visio small caps in the editing view', () => {
	it('measures the lowercase letters as capitals at 0.8 of the size', () => {
		vi.stubGlobal('CanvasRenderingContext2D', class {});
		vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({} as never);
		const width = measureBrowserText('ab cd', run('ab cd')) * 72;
		// 55.57 pt less the paragraph mark's space.
		expect(width).toBeCloseTo(55.57 - (278 / 1000) * 20, 1);
		vi.unstubAllGlobals();
	});

	it('draws one span per piece: capitals, the lowercase letters at 0.8', () => {
		const text: VisioText = {
			plainText: 'Hello World ab1',
			runs: [run('Hello World ab1')],
			fontFamily: 'Arial',
			fontSize: 20 / 72,
			color: '#000000',
			horizontalAlign: 'left',
			verticalAlign: 'top',
			transform: [1, 0, 0, 1, 0, 0],
			width: 6,
			height: 1,
			margins: { left: 0, right: 0, top: 0, bottom: 0 },
		};
		vi.stubGlobal('CanvasRenderingContext2D', class {});
		vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({} as never);
		const spans = [...renderText(text, new Set()).querySelectorAll('tspan tspan')];
		vi.unstubAllGlobals();
		expect(
			spans.map((span) => [span.textContent, Number(span.getAttribute('font-size')) * 72]),
		).toEqual([
			['H', expect.closeTo(20, 6)],
			['ELLO', expect.closeTo(16, 6)],
			[' W', expect.closeTo(20, 6)],
			['ORLD', expect.closeTo(16, 6)],
			[' ', expect.closeTo(20, 6)],
			['AB', expect.closeTo(16, 6)],
			['1', expect.closeTo(20, 6)],
		]);
	});
});
