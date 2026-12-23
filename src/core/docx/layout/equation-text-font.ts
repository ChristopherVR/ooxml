// The font of the normal text (`m:nor`) in an equation. Word draws such a run as ordinary text: in
// the font its own `w:rFonts` names, else in the one the equation inherits from its paragraph,
// while the mathematics around it stays in the math font (the native PDF of `tdf170171`, whose
// `+` is normal text without a font of its own).
import type { MathTextFace, MathTextFont } from '../../math/omml-text-font';
import type { OmmlNode } from '../../math/omml-node';
import { resolveThemeFontReference } from '../default-theme';
import type { FontFallback } from '../font-table';
import { isStTheme } from '../generated/wml-simple-types';
import { THEME_FONT_ATTRIBUTES, type ThemeCatalog } from '../theme-model';
import { cssFontStack } from './fonts';
import type { TextMeasurer } from './measure';
import { isEastAsianChar } from './text-breaks';

type Slot = 'ascii' | 'hAnsi' | 'eastAsia';

/** What an equation inherits: the fonts of its run, and how the document resolves font names. */
export interface EquationFonts {
	/** The run's font for ASCII, for other Latin and symbol characters, and for East Asian ones. */
	latin: string;
	hAnsi: string;
	eastAsia: string;
	theme?: ThemeCatalog | undefined;
	fallbacks?: ReadonlyMap<string, FontFallback> | undefined;
	measurer?: TextMeasurer | undefined;
}

/** Whether the equation markup has a normal-text run, the only text these fonts matter to. */
export const hasNormalText = (omml: string): boolean => /[<:]nor[\s/>]/u.test(omml);

const slotOf = (char: string): Slot =>
	char.codePointAt(0)! < 0x80 ? 'ascii' : isEastAsianChar(char) ? 'eastAsia' : 'hAnsi';

const attribute = (node: OmmlNode, name: string): string | undefined => {
	const value = node[`@_${name}`];
	return typeof value === 'string' && value.trim() ? value.trim() : undefined;
};

/** The font a run's own `w:rFonts` gives `slot`: its theme reference first, as in body text. */
function ownFamily(own: OmmlNode, slot: Slot, theme?: ThemeCatalog): string | undefined {
	const reference = attribute(own, THEME_FONT_ATTRIBUTES[slot][0]);
	const themed = isStTheme(reference)
		? resolveThemeFontReference(theme, reference, slot)
		: undefined;
	return themed ?? attribute(own, slot);
}

export function equationTextFont(fonts: EquationFonts): MathTextFont {
	const faces = new Map<string, MathTextFace | undefined>();
	function face(family: string): MathTextFace | undefined {
		// The math font itself: such text is drawn with the rest of the equation.
		if (/^cambria math$/iu.test(family)) return undefined;
		const fallback = fonts.fallbacks?.get(family.toLowerCase());
		const { measurer } = fonts;
		return {
			css: cssFontStack(family, fallback),
			...(measurer && {
				widthOf: (text, font) =>
					measurer.widthOf(text, { family, ...(fallback && { fallback }), ...font }),
			}),
		};
	}
	return {
		faceOf(char, own) {
			const slot = slotOf(char);
			const inherited =
				slot === 'ascii' ? fonts.latin : slot === 'hAnsi' ? fonts.hAnsi : fonts.eastAsia;
			const family = ownFamily(own, slot, fonts.theme) ?? inherited;
			if (!faces.has(family)) faces.set(family, face(family));
			return faces.get(family);
		},
	};
}
