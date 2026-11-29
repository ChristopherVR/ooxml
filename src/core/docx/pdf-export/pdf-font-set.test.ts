import { expect, it, vi } from 'vitest';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { DocxPdfFontSet } from './pdf-font-set';

it('keeps font ranking stable while checking coverage for each piece of text', () => {
	const data = syntheticTrueType();
	const substitute = vi.fn((family: string) => (family === 'Missing' ? 'Preferred' : undefined));
	const fonts = new DocxPdfFontSet(
		[
			{ family: 'Symbol', data: syntheticTrueType([[0x263a, 1]], 0) },
			{ family: 'Fallback', data: syntheticTrueType([[0x03a9, 1]]) },
			{ family: 'Preferred', data },
			{ family: 'Preferred', bold: true, data },
			{ family: 'Second choice', bold: true, data },
		],
		{ substitute },
	);
	expect(fonts.pick('Missing', false, false, 'A')).toBe(fonts.fonts[2]);
	expect(fonts.pick('Missing', false, false, 'Ω')).toBe(fonts.fonts[1]);
	expect(fonts.pick('Missing', false, false, '☺')).toBeUndefined();
	expect(substitute).toHaveBeenCalledExactlyOnceWith('Missing');
	expect(fonts.pick('Missing', true, false, 'B')).toBe(fonts.fonts[3]);
	expect(fonts.pick(' "preferred", Second choice', true, false, 'B')).toBe(fonts.fonts[3]);
	expect(fonts.pick('Symbol', false, false, '☺')).toBe(fonts.fonts[0]);
	expect(fonts.has('Missing')).toBe(true);
	expect(fonts.has('Unknown')).toBe(false);
});
