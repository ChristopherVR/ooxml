/**
 * The upright characters of vertical text in a page SVG: `<text data-pdf-vertical>`. A font has forms of
 * its own for some of them (brackets, dashes, commas, small kana), which a browser takes with
 * `font-feature-settings: "vert"`. Loaded only for a page with such text (`prepareSvgText`).
 */
import { featureGlyph } from '../../text/truetype/glyph-substitution';
import type { TrueTypeFont } from '../../text/truetype/parse';
import { resolvePdfTextFont } from './pdf-drawing-font';
import type { PdfFontSet } from './pdf-embedded-font';
import { childElements, descendantElements } from './pdf-svg-dom';
import { inherited, number } from './pdf-svg-style';
import type { ShapedSpan, SvgFontFamilyMapper } from './pdf-svg-text';

/** A font can list the feature under one of these only. */
const SCRIPTS = ['hani', 'kana', 'hang', 'latn'];

function verticalGlyph(font: TrueTypeFont, character: string): number {
	const glyph = font.glyphFor(character.codePointAt(0)!);
	for (const script of SCRIPTS) {
		const own = featureGlyph(font, glyph, 'vert', script);
		if (own) return own;
	}
	return glyph;
}

export function verticalSvgText(
	svg: Element,
	shaped: WeakMap<Element, ShapedSpan>,
	fonts: PdfFontSet,
	familyOf: SvgFontFamilyMapper,
): void {
	for (const text of descendantElements(svg)) {
		if (!text.hasAttribute('data-pdf-vertical')) continue;
		for (const span of descendantElements(text)) {
			const value = span.textContent ?? '';
			if (span.localName !== 'tspan' || childElements(span).length || !value) continue;
			const weight = inherited(span, 'font-weight') ?? '';
			const font = resolvePdfTextFont(
				value,
				familyOf(inherited(span, 'font-family') ?? ''),
				weight === 'bold' || number(weight) >= 600,
				inherited(span, 'font-style') === 'italic',
				fonts,
			);
			if (font?.kind !== 'embedded') continue;
			const face = font.font;
			const glyphs = Array.from(value, (character) => ({
				glyph: verticalGlyph(face.font, character),
				text: character,
			}));
			if (glyphs.some(({ glyph, text }) => glyph !== face.font.glyphFor(text.codePointAt(0)!)))
				shaped.set(span, {
					font,
					spacing: { glyphs },
					width: face.width(value),
					count: glyphs.length,
				});
		}
	}
}
