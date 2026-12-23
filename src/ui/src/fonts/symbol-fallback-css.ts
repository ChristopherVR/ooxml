// The bundled symbol face as a self-contained `@font-face` rule (about 100 KB of font data).
// Exporters that write files or documents (the SVG file, the print document) import it, so their
// functions stay synchronous; the page loads it on first use (`symbol-fallback.ts`), so a deck
// without symbol text never downloads it.
import { quotedCssUrl } from 'ooxml-core/opc';
import { SYMBOL_FALLBACK_FAMILY } from 'ooxml-core/text';

import { SYMBOL_FALLBACK_DATA } from './assets/symbol-fallback-data';

/** Self-contained font data: also collected by the slide image/print exporter. */
export const SYMBOL_FALLBACK_CSS = `@font-face {
	font-family: "${SYMBOL_FALLBACK_FAMILY}";
	src: ${quotedCssUrl(SYMBOL_FALLBACK_DATA)} format("woff2");
	font-style: normal;
	font-weight: 400;
	font-display: swap;
	unicode-range: U+2000-2BFF;
}`;
