import { afterEach, expect, it, vi } from 'vitest';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { PdfFontSet } from './pdf-embedded-font';
import { staticPdfFonts } from './pdf-static-text';

afterEach(() => {
	vi.restoreAllMocks();
});

it('ranks each family and style once for a static export', () => {
	const data = syntheticTrueType();
	const fonts = staticPdfFonts({
		fonts: [
			{ family: 'Body', data },
			{ family: 'Body', bold: true, data },
		],
		fontSubstitutions: { Missing: 'Body' },
	});
	const rank = vi.spyOn(
		PdfFontSet.prototype as unknown as { rankCandidates: () => unknown },
		'rankCandidates',
	);
	expect(fonts.pick('Missing', false, false, 'A')).toBe(fonts.fonts[0]);
	expect(fonts.pick('Missing', false, false, 'B')).toBe(fonts.fonts[0]);
	expect(fonts.pick('Missing', true, false, 'A')).toBe(fonts.fonts[1]);
	expect(fonts.pick('Missing', true, false, 'B')).toBe(fonts.fonts[1]);
	expect(rank).toHaveBeenCalledTimes(2);
});
