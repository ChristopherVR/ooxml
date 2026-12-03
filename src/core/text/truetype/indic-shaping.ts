import { create, registerFormat, registerShaper } from 'fontkit/core';
import { TTFFont } from 'fontkit/formats/TTFFont';
import { TrueTypeCollection } from 'fontkit/formats/TrueTypeCollection';
import { IndicShaper } from 'fontkit/shapers/IndicShaper';
import type { TrueTypeFont } from './parse';

registerFormat(TTFFont);
registerFormat(TrueTypeCollection);
registerShaper(IndicShaper);

export interface PositionedGlyph {
	glyph: number;
	text: string;
	xAdvance: number;
	xOffset: number;
	yOffset: number;
}

type FontKit = Extract<ReturnType<typeof create>, { layout: unknown }>;

/** OpenType substitution and positioning in font units, using the same face as the PDF subset. */
export function createIndicShaper() {
	const fonts = new WeakMap<Uint8Array, FontKit | undefined>();
	return (font: TrueTypeFont, text: string, kern: boolean): PositionedGlyph[] | undefined => {
		if (!/\p{Script=Devanagari}/u.test(text) || !font.tables.has('GSUB')) return undefined;
		try {
			if (!fonts.has(font.data)) {
				const parsed = create(font.data);
				fonts.set(font.data, 'fonts' in parsed ? parsed.fonts[0] : parsed);
			}
			const run = fonts.get(font.data)?.layout(text, { kern });
			if (!run || run.glyphs.some(({ id }) => !id || id >= font.glyphCount)) return undefined;
			const characters = [...text];
			// Substituted glyphs can be reordered. Write the original text in logical order for selection.
			let offset = 0;
			const glyphs = run.glyphs.map(({ id, codePoints }, index) => {
				const next = offset + codePoints.length;
				const source = characters.slice(offset, next).join('');
				offset = next;
				return { glyph: id, text: source, ...run.positions[index]! };
			});
			return offset === characters.length && glyphs.every((glyph) => glyph.text)
				? glyphs
				: undefined;
		} catch {
			return undefined;
		}
	};
}

export type IndicShaper = ReturnType<typeof createIndicShaper>;
