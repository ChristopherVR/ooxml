import { describe, expect, it } from 'vitest';

import { buildBulletMarkerStyle } from './paragraph-bullet-marker-style';

const bullet = (fontFamily?: string) => ({ marker: '+', isNumbered: false, fontFamily });

describe('buildBulletMarkerStyle typeface', () => {
	it('falls back to the base family of a weight or style variant named in a:buFont', () => {
		const style = buildBulletMarkerStyle(bullet('Lato Light Italic'), undefined, 1, undefined);
		expect(style.fontFamily).toMatch(/^"Lato Light Italic", "?Lato"?,/u);
		expect(style.fontWeight).toBe(300);
		expect(style.fontStyle).toBe('italic');
	});

	it('uses any other a:buFont as it is', () => {
		expect(buildBulletMarkerStyle(bullet('Wingdings'), undefined, 1, undefined).fontFamily).toBe(
			'Wingdings',
		);
		expect(buildBulletMarkerStyle(bullet('Lato'), undefined, 1, undefined).fontFamily).toBe('Lato');
	});
});

describe('buildBulletMarkerStyle size', () => {
	const run = { text: 'Item', style: { fontSize: 24 } };
	const sized = (fields: { sizePts?: number; sizePercent?: number }) =>
		buildBulletMarkerStyle({ ...bullet(), ...fields }, run, 1, undefined).fontSize;

	it('draws a:buSzPts in points, 96 px to the inch like the run sizes', () => {
		expect(sized({ sizePts: 9 })).toBe('12px');
	});

	it('draws a:buSzPct as a share of the first run', () => {
		expect(sized({ sizePercent: 50 })).toBe('12px');
	});

	it('follows an autofit scale unless the size is absolute', () => {
		const scaled = (fields: { sizePts?: number }) =>
			buildBulletMarkerStyle({ ...bullet(), ...fields }, run, 0.5, undefined).fontSize;
		expect(scaled({})).toBe('12px');
		expect(scaled({ sizePts: 18 })).toBe('24px');
	});
});
