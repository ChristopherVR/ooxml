/**
 * The fonts a viewer has as `@font-face` rules, for documents that cannot see the page's fonts.
 *
 * Host fonts (the `fonts` option) are registered as `FontFace` objects, which only the page
 * itself uses, and a deck's embedded fonts are `@font-face` rules in the page's own `<style>`
 * (`embedded-fonts-sheet.ts`). A slide drawn into an SVG image (the `foreignObject` raster
 * export, `foreign-object-font-embed.ts`) or printed from another document (`svg-print.ts`)
 * carries its fonts as CSS, so each viewer registers a source of rules here: its host fonts with
 * {@link registerHostFontFaceCss}, its deck's embedded fonts with
 * {@link registerEmbeddedFontFaceCss}. The raster export already copies the page's `<style>`
 * rules and adds {@link collectHostFontFaceCss}; vector print adds both kinds,
 * {@link collectPrintFontFaceCss}.
 *
 * @module render/host-font-face-css
 */

import { SYMBOL_FALLBACK_CSS, SYMBOL_FALLBACK_FAMILY } from '../../fonts/symbol-fallback';

type Source = () => readonly string[];

const host = new Set<Source>();
const embedded = new Set<Source>();

const register = (sources: Set<Source>, source: Source) => {
	sources.add(source);
	return () => {
		sources.delete(source);
	};
};

/** The rules of `sets` after `first`, in order, without repeated rules, or `''`. */
function collect(first: readonly string[], ...sets: Set<Source>[]): string {
	const rules = new Set(first);
	for (const sources of sets) {
		for (const source of sources) {
			for (const rule of source()) {
				if (rule && !rule.includes('<')) rules.add(rule);
			}
		}
	}
	return [...rules].join('\n\n');
}

/** Add a source of host font rules (one `@font-face` block per entry). Returns its removal. */
export function registerHostFontFaceCss(source: Source): () => void {
	return register(host, source);
}

/** Add a source of a deck's embedded font rules. Returns its removal. */
export function registerEmbeddedFontFaceCss(source: Source): () => void {
	return register(embedded, source);
}

/**
 * Every registered host font as `@font-face` CSS, without repeated rules, or `''`. A rule that
 * contains `<` is dropped, so the text can never close the `<style>` it is placed in.
 */
export function collectHostFontFaceCss(): string {
	return collect([], host);
}

/**
 * The embedded fonts of the open decks, then the host fonts (which win for the same face, as
 * they do on the page), as {@link collectHostFontFaceCss} gives them: what a printed document
 * needs to draw the slides in the faces the page shows. When one of `pages` (the printed slide
 * SVGs) names the bundled symbol face, which the SVG export gives symbol-font text, its rule
 * (about 100 KB) comes first; a deck without symbol text does not carry it.
 */
export function collectPrintFontFaceCss(pages: readonly string[] = []): string {
	const symbols = pages.some((page) => page.includes(SYMBOL_FALLBACK_FAMILY));
	return collect(symbols ? [SYMBOL_FALLBACK_CSS] : [], embedded, host);
}
