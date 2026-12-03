import type { PdfEmbeddedFont } from '../../pdf/write/pdf-embedded-font';
import { substituteLigatures } from '../../text/truetype/ligature-substitution';
import { ligatureFeatureTags, type Ligatures } from '../ligatures';

export function pdfLigatureGlyphs(font: PdfEmbeddedFont, text: string, ligatures?: Ligatures) {
	return ligatures && !font.font.symbolEncoded
		? substituteLigatures(font.font, text, ligatureFeatureTags(ligatures))
		: undefined;
}
