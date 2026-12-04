/**
 * The fonts a printed document carries. Kept apart from `host-font-face-css.ts`, which the page
 * uses while it renders, because it holds the bundled symbol face's data (about 100 KB) that only
 * a print needs.
 *
 * @module render/print-font-face-css
 */

import { SYMBOL_FALLBACK_FAMILY } from 'ooxml-core/text';

import { SYMBOL_FALLBACK_CSS } from '../../fonts/symbol-fallback-css';
import { collectDeckAndHostFontFaceCss } from './host-font-face-css';

/**
 * The embedded fonts of the open decks, then the host fonts (which win for the same face, as
 * they do on the page), as `collectHostFontFaceCss` gives them: what a printed document
 * needs to draw the slides in the faces the page shows. When one of `pages` (the printed slide
 * SVGs) names the bundled symbol face, which the SVG export gives symbol-font text, its rule
 * (about 100 KB) comes first; a deck without symbol text does not carry it.
 */
export function collectPrintFontFaceCss(pages: readonly string[] = []): string {
	const symbols = pages.some((page) => page.includes(SYMBOL_FALLBACK_FAMILY));
	return collectDeckAndHostFontFaceCss(symbols ? [SYMBOL_FALLBACK_CSS] : []);
}
