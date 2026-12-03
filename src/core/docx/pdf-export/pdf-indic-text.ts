import type { PdfEmbeddedFont } from '../../pdf/write/pdf-embedded-font';
import type { PdfTextSpacing, PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { PositionedGlyph } from '../../text/truetype/indic-shaping';

/** Place substituted glyphs with their OpenType offsets, retaining the source text in the CMap. */
export function paintIndicText(
	page: PdfVectorPage,
	font: PdfEmbeddedFont,
	fontSize: number,
	x: number,
	y: number,
	glyphs: readonly PositionedGlyph[],
	options: PdfTextSpacing,
	writeSpace: boolean,
): void {
	const unit = fontSize / font.font.unitsPerEm;
	const scale = (options.scale ?? 100) / 100;
	const spacing = options.character ?? 0;
	const drawSize = options.drawSize ?? fontSize;
	let left = x;
	const glyphOptions = { ...options, character: 0, word: 0 };
	for (const glyph of glyphs) {
		page.embeddedText(
			font,
			drawSize,
			left + glyph.xOffset * unit * scale,
			y - glyph.yOffset * unit,
			glyph.text,
			{ ...glyphOptions, glyphs: [glyph] },
		);
		left += (glyph.xAdvance * unit + spacing * [...glyph.text].length) * scale;
	}
	if (writeSpace) page.embeddedText(font, drawSize, left, y, ' ', options);
}
