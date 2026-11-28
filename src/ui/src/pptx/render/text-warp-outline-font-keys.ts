/**
 * Keys and byte helpers of the WordArt glyph-outline font cache
 * (`text-warp-outline-font-cache.ts`), kept apart so the cache module holds only its state.
 *
 * @module render/text-warp-outline-font-keys
 */

/**
 * The bytes as a real `ArrayBuffer`, which `opentype.parse` wants; `bytes` may be a view over a
 * larger buffer (e.g. `rawFontData` sliced from a ZIP entry), so this copies only the bytes this
 * font actually owns.
 */
export function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = bytes.slice();
	return copy.buffer as ArrayBuffer;
}

/**
 * The primary family name out of a CSS `font-family` VALUE, which may be a
 * comma-separated fallback list with quoted entries (e.g.
 * `'"Calibri", "Carlito", sans-serif'`, what `getSubstituteFontFamily` in
 * `ooxml-core/pptx` returns and every binding's segment-font resolver
 * passes through the cache) - a plain, single family name (what
 * `PptxEmbeddedFont.name` and `collectReferencedFontFamilies` already
 * produce) passes through unchanged.
 */
export function primaryFontFamily(family: string): string {
	const first = family.split(',')[0] ?? family;
	return first.trim().replace(/^['"]|['"]$/gu, '');
}

/** Whether two font files hold the same bytes (the same view is the fast case). */
export function sameBytes(a: Uint8Array | undefined, b: Uint8Array): boolean {
	if (a === b) {
		return true;
	}
	if (!a || a.length !== b.length) {
		return false;
	}
	for (let i = 0; i < a.length; i += 1) {
		if (a[i] !== b[i]) {
			return false;
		}
	}
	return true;
}

/** The cache key of a `(family, bold, italic)` variant. */
export function cacheKey(family: string, bold: boolean, italic: boolean): string {
	return `${primaryFontFamily(family).toLowerCase()}|${bold ? 1 : 0}|${italic ? 1 : 0}`;
}
