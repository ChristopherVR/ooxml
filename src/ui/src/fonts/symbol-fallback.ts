import { SYMBOL_FALLBACK_FAMILY, withSymbolFallbackFamily } from 'ooxml-core/text';

export { SYMBOL_FALLBACK_FAMILY };
const STYLE_ID = 'ooxml-symbol-fallback';

let rule: Promise<string> | undefined;
/** The page's pending injection of the face, while its rule is still loading. */
let injecting: Promise<void> | undefined;

/**
 * The bundled symbol face's `@font-face` rule (font data inline, about 100 KB), loaded once on
 * first use. A failed load (offline with a cold cache) is retried by the next call.
 */
export function loadSymbolFallbackCss(): Promise<string> {
	rule ??= import('./symbol-fallback-css').then(
		(module) => module.SYMBOL_FALLBACK_CSS,
		(error: unknown) => {
			rule = undefined;
			throw error;
		},
	);
	return rule;
}

/**
 * Settles once the face a page asked for (through {@link withSymbolFallback}) is among its
 * `<style>` rules, at once when none is pending. Exports that copy the page's rules wait for it.
 */
export function symbolFallbackSettled(): Promise<void> {
	return injecting ?? Promise.resolve();
}

function inject(doc: Document): void {
	if (injecting || doc.getElementById(STYLE_ID)) return;
	const done = loadSymbolFallbackCss().then(
		(css) => {
			if (doc.getElementById(STYLE_ID)) return;
			const sheet = doc.createElement('style');
			sheet.id = STYLE_ID;
			sheet.textContent = css;
			doc.head.appendChild(sheet);
		},
		() => undefined,
	);
	const pending: Promise<void> = done.finally(() => {
		if (injecting === pending) injecting = undefined;
	});
	injecting = pending;
}

/**
 * Keep the authored face first; CSS selects this face only for missing glyphs. The face itself
 * joins the page when its data has loaded (the first call starts that); the browser then
 * repaints the text that names it.
 */
export function withSymbolFallback(family: string): string {
	if (typeof document !== 'undefined') inject(document);
	return withSymbolFallbackFamily(family);
}
