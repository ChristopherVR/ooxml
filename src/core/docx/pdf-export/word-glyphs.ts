import type { TrueTypeFont } from '../../text/truetype/parse';
import { substituteGlyphs } from '../../text/truetype/glyph-substitution';
import { ligatureFeatureTags, type Ligatures } from '../ligatures';
import type { NumberTypography } from '../number-typography';

export function shapeWordGlyphs(
	font: TrueTypeFont,
	text: string,
	{ ligatures, numSpacing, numForm }: NumberTypography & { ligatures?: Ligatures },
) {
	if (
		font.symbolEncoded ||
		(ligatures === undefined && numSpacing === undefined && numForm === undefined)
	)
		return undefined;
	const features = ligatureFeatureTags(ligatures);
	if (numSpacing === 'proportional') features.push('pnum');
	if (numSpacing === 'tabular') features.push('tnum');
	if (numForm === 'lining') features.push('lnum');
	if (numForm === 'oldStyle') features.push('onum');
	return substituteGlyphs(font, text, features);
}
