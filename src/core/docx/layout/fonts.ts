import type { FontFallback } from '../font-table';
import { metricFontFamily } from '../../text/metric-font-family';
import { DEFAULT_FONT_FAMILY } from './units';
import { familyKeys, wordDefaultFaces } from '../word-default-faces';

/**
 * Word's pagination policy uses metric-compatible substitutes from shared text. A font Word
 * neither has nor knows is measured with the face Word draws it with (Calibri or Cambria, or their
 * clones), as the PDF export draws it, rather than with the browser's generic family: an installed
 * copy of the font still comes first.
 */
export function cssFontStack(family: string | undefined, fallback?: FontFallback): string {
	const name = family?.trim() || DEFAULT_FONT_FAMILY;
	return metricFontFamily(name, fallback, wordDefaultFaces(familyKeys(name, fallback), fallback));
}
