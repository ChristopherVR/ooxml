import { SYMBOL_FALLBACK_FAMILY, withSymbolFallbackFamily } from 'ooxml-core/text';

import { SYMBOL_FALLBACK_DATA } from './assets/symbol-fallback-data';

export { SYMBOL_FALLBACK_FAMILY };
const STYLE_ID = 'ooxml-symbol-fallback';

/** Self-contained font data: also collected by the slide image/print exporter. */
export const SYMBOL_FALLBACK_CSS = `@font-face {
	font-family: "${SYMBOL_FALLBACK_FAMILY}";
	src: url("${SYMBOL_FALLBACK_DATA}") format("woff2");
	font-style: normal;
	font-weight: 400;
	font-display: swap;
	unicode-range: U+2000-2BFF;
}`;

/** Keep the authored face first; CSS selects this face only for missing glyphs. */
export function withSymbolFallback(family: string): string {
	if (typeof document !== 'undefined' && !document.getElementById(STYLE_ID)) {
		const sheet = document.createElement('style');
		sheet.id = STYLE_ID;
		sheet.textContent = SYMBOL_FALLBACK_CSS;
		document.head.appendChild(sheet);
	}
	return withSymbolFallbackFamily(family);
}
