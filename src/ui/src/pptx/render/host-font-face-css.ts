/**
 * The host fonts as `@font-face` rules, for documents that cannot see the page's `FontFaceSet`.
 *
 * Host fonts (the `fonts` option) are registered as `FontFace` objects, which only the page
 * itself uses. A slide drawn into an SVG image (the `foreignObject` raster export,
 * `foreign-object-font-embed.ts`) or printed from another document (`svg-print.ts`) carries its
 * fonts as CSS, so each viewer's host fonts register a source of rules here and those paths add
 * {@link collectHostFontFaceCss} to what they embed.
 *
 * @module render/host-font-face-css
 */

const sources = new Set<() => readonly string[]>();

/** Add a source of rules (one `@font-face` block per entry). Returns its removal. */
export function registerHostFontFaceCss(source: () => readonly string[]): () => void {
	sources.add(source);
	return () => {
		sources.delete(source);
	};
}

/**
 * Every registered host font as `@font-face` CSS, without repeated rules, or `''`. A rule that
 * contains `<` is dropped, so the text can never close the `<style>` it is placed in.
 */
export function collectHostFontFaceCss(): string {
	const rules = new Set<string>();
	for (const source of sources) {
		for (const rule of source()) {
			if (rule && !rule.includes('<')) rules.add(rule);
		}
	}
	return [...rules].join('\n\n');
}
