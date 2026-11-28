/**
 * The host's font files in the print document. Printing and Print Preview draw in their own frame,
 * whose `FontFaceSet` does not see the faces added to the editor's page, so the files the host
 * supplied (`fonts`, see `host-fonts.ts`) are written into the frame as `@font-face` rules with a
 * `data:` source. Nothing is fetched: the bytes are already on the page.
 *
 * @module xlsx/print-fonts
 */
import type { PdfFontFile } from 'ooxml-core/pdf/write';
import { hostFontFaceCss } from '../fonts/host-font-css';

/** How long printing waits for the frame's faces before it prints anyway. */
export const PRINT_FONT_WAIT_MS = 3000;

/** `@font-face` rules for `files` (the shared `hostFontFaceCss`); empty for none. */
export function printFontCss(files: readonly PdfFontFile[]): string {
	return hostFontFaceCss(files);
}

/** `html` (a `buildPrintHtml` document) with the rules for `files` at the end of its head. */
export function withPrintFonts(html: string, files: readonly PdfFontFile[]): string {
	const css = printFontCss(files);
	if (!css) return html;
	const at = html.indexOf('</head>');
	const style = `<style data-xve-host-fonts>\n${css}\n</style>`;
	return at < 0 ? `${style}${html}` : `${html.slice(0, at)}${style}${html.slice(at)}`;
}

/**
 * Resolves once the faces the print document declares have loaded (or failed), or after
 * {@link PRINT_FONT_WAIT_MS}; at once when the document declares none or has no `FontFaceSet`.
 */
export function printFontsLoaded(doc: Document): Promise<void> {
	const set = doc.fonts as FontFaceSet | undefined;
	if (!set || !doc.querySelector('style[data-xve-host-fonts]')) return Promise.resolve();
	const loads = [...set].map((face) =>
		face.load().then(
			() => undefined,
			() => undefined,
		),
	);
	return new Promise((resolve) => {
		const timer = setTimeout(resolve, PRINT_FONT_WAIT_MS);
		void Promise.all(loads).then(() => {
			clearTimeout(timer);
			resolve();
		});
	});
}
