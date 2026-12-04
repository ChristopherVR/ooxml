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
 * `collectPrintFontFaceCss` (`print-font-face-css.ts`).
 *
 * @module render/host-font-face-css
 */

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
 * they do on the page), after the rules of `first`, without repeated rules, or `''`.
 * `collectPrintFontFaceCss` (`print-font-face-css.ts`) puts the symbol face first.
 */
export function collectDeckAndHostFontFaceCss(first: readonly string[] = []): string {
	return collect(first, embedded, host);
}
