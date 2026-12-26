// @vitest-environment jsdom
import { expect, it } from 'vitest';
import type { ImageObject, ThemePalette } from 'ooxml-core/xlsx';
import { pictureArt } from './picture-frame';

it('draws a theme colour of a Graphics Fill in the colour of the workbook theme', () => {
	const picture = {
		kind: 'image',
		effects: [
			{
				kind: 'standard',
				name: 'clrRepl',
				colors: [{ kind: 'scheme', value: 'accent1', transforms: [] }],
			},
		],
	} as unknown as ImageObject;
	// dk1, lt1, dk2, lt2, accent1
	const theme = {
		colors: ['000000', 'FFFFFF', '000000', 'FFFFFF', 'FF0000'],
	} as unknown as ThemePalette;
	const svg = pictureArt(document, picture, 'blob:icon', { w: 40, h: 40 }, theme);
	expect(svg.querySelector('feColorMatrix')?.getAttribute('values')).toBe(
		'0 0 0 0 1 0 0 0 0 0 0 0 0 0 0 0 0 0 1 0',
	);
	expect(svg.dataset.unappliedPictureEffects).toBeUndefined();
});
