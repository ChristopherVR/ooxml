/**
 * DOM-touching print-window lifecycle, shared by every binding's raster
 * print path (`window.open`-based; the Svelte binding avoids all of this by
 * printing through a hidden iframe instead and has no need for it).
 *
 * `window.open` is only exempt from popup blocking while it runs as part of
 * the original user-gesture call stack; the instant a caller `await`s
 * anything first (rasterising slides one by one for notes/handouts), the
 * browser no longer considers the call gesture-initiated and silently blocks
 * it -- `window.open` just returns `null`, no error, no console warning. Each
 * binding's raster print path used to build its whole document before ever
 * calling `window.open`, so print silently did nothing the moment that build
 * crossed an `await`.
 *
 * The fix: open the window FIRST, synchronously, with a placeholder page,
 * then write the real document into that same window once it's ready. These
 * two functions are the whole fix; every binding's print handler just calls
 * them at the right points instead of re-implementing this dance itself.
 *
 * `window.open` is called WITHOUT `noopener`: with it, Chrome returns `null`
 * from `window.open` itself even though the tab genuinely opens (confirmed
 * live), so every caller here reads that as "popup blocked", bails out
 * having already left a stray blank tab behind, and never writes the print
 * document into it - the exact "print opens a blank tab and does nothing"
 * report this file exists to prevent. `noopener` protects against a page
 * reaching back into ITS OPENER via `window.opener` (reverse tabnabbing),
 * which only matters for a window opened to a third-party URL; this window
 * is opened blank (`''`) and filled entirely with the app's own
 * document.write() output, so there is no opener relationship worth cutting.
 */
import { escapeHtml } from './html-escape';

/**
 * Open a blank print window right now, synchronously, still inside the
 * click's call stack, with a placeholder page. Returns `null` if the popup
 * was blocked (fully disabled popups, say) -- callers should surface that to
 * the user (e.g. "allow popups for this site to print") rather than silently
 * doing nothing.
 *
 * @param preparingLabel - Host-translated "Preparing to print…" text shown
 *   in the placeholder while the real document is assembled.
 */
export function openPendingPrintWindow(preparingLabel: string): Window | null {
	const printWindow = window.open('', '_blank');
	if (!printWindow) {
		return null;
	}
	const safeLabel = escapeHtml(preparingLabel);
	printWindow.document.open();
	printWindow.document.write(
		`<!doctype html><title>${safeLabel}</title><body style="font:14px system-ui;color:#666;padding:2rem">${safeLabel}</body>`,
	);
	printWindow.document.close();
	return printWindow;
}

const NO_SCRIPT_POLICY =
	"<meta http-equiv=\"Content-Security-Policy\" content=\"script-src 'none'; object-src 'none'; base-uri 'none'\">";

/**
 * `htmlDocument` with a policy that lets no script run in it. This window is same-origin with the
 * app (it is opened blank and written to), so a script that slipped into the print markup would
 * run with the app's access; no print document needs one. The policy goes as early as the markup
 * allows (after `<head>`, else `<html>`, else the doctype) so a doctype stays first.
 */
export function withoutScriptPolicy(htmlDocument: string): string {
	const end =
		openTagEnd(htmlDocument, 'head') ??
		openTagEnd(htmlDocument, 'html') ??
		/^\s*<!doctype[^>]*>/iu.exec(htmlDocument)?.[0].length;
	return end === undefined
		? NO_SCRIPT_POLICY + htmlDocument
		: htmlDocument.slice(0, end) + NO_SCRIPT_POLICY + htmlDocument.slice(end);
}

/**
 * The index just past the first `<name>` or `<name ...>` start tag (any case), in linear time. A
 * regular expression such as `/<head(?:\s[^>]*)?>/` rescans the rest of the document from every
 * `<head` with no `>` after it, quadratic in a document of many unclosed `<head` (CodeQL
 * js/polynomial-redos). Here a tag that has no `>` after it ends the search: no later one has.
 */
function openTagEnd(html: string, name: string): number | undefined {
	const start = new RegExp(`<${name}`, 'giu');
	for (let match = start.exec(html); match; match = start.exec(html)) {
		const after = match.index + match[0].length;
		const next = html.charAt(after);
		if (next === '>') return after + 1;
		if (!/\s/u.test(next)) continue;
		const close = html.indexOf('>', after);
		return close < 0 ? undefined : close + 1;
	}
	return undefined;
}

/**
 * Write the final print document into an already-open print window (from
 * {@link openPendingPrintWindow}, or opened directly for a path that never
 * awaits anything first), focus it, and trigger the print dialog.
 */
export function finishPrintWindow(printWindow: Window, htmlDocument: string): void {
	printWindow.document.open();
	printWindow.document.write(withoutScriptPolicy(htmlDocument));
	printWindow.document.close();
	printWindow.focus();
	printWhenLoaded(printWindow, printLoadWaitMs(htmlDocument.length));
}

/** How long to wait for the print window's `load` event before printing anyway. */
export const PRINT_WINDOW_LOAD_FALLBACK_MS = 2000;
/** The longest wait for `load`, however large the document. */
const PRINT_WINDOW_LOAD_MAX_MS = 30_000;

/** How long to wait for the `load` of a document: half a second more per million characters. */
export function printLoadWaitMs(characters: number): number {
	return Math.min(PRINT_WINDOW_LOAD_MAX_MS, PRINT_WINDOW_LOAD_FALLBACK_MS + characters / 2000);
}

/** How long a loaded print document may wait for its own `@font-face` faces. */
export const PRINT_FONTS_WAIT_MS = 1500;

/**
 * Run `print` once `doc`'s fonts have loaded when some are still loading (a document that brings
 * its own `@font-face` rules, such as the host fonts of a vector print), at most
 * {@link PRINT_FONTS_WAIT_MS}; at once otherwise.
 */
export function printWhenFontsReady(doc: Document | undefined, print: () => void): void {
	const fonts = doc?.fonts;
	if (!fonts || fonts.status !== 'loading') {
		print();
		return;
	}
	let done = false;
	const run = () => {
		if (done) return;
		done = true;
		print();
	};
	fonts.ready.then(run, run);
	setTimeout(run, PRINT_FONTS_WAIT_MS);
}

/**
 * Print `printWindow` once its document has loaded (its pictures and fonts are in, which a fixed
 * delay did not guarantee, and iOS ignores a `print()` that runs before load), then close it after
 * printing. Prints once: on `load`, at once when the document is already complete, or after
 * `waitMs` if `load` never fires.
 */
export function printWhenLoaded(
	printWindow: Window,
	waitMs: number = PRINT_WINDOW_LOAD_FALLBACK_MS,
): void {
	let printed = false;
	const run = () => {
		if (printed) return;
		printed = true;
		printWindow.removeEventListener('load', run);
		printWindow.addEventListener('afterprint', () => printWindow.close(), { once: true });
		printWhenFontsReady(printWindow.document, () => {
			printWindow.focus();
			printWindow.print();
		});
	};
	if (printWindow.document.readyState === 'complete') {
		setTimeout(run, 0);
		return;
	}
	printWindow.addEventListener('load', run, { once: true });
	setTimeout(run, waitMs);
}

/**
 * Open a print window and write a complete document into it in one
 * synchronous call. Only safe for a path that never `await`s before this
 * point (outline; direct SVG slides) -- one that does needs the
 * `openPendingPrintWindow`/`finishPrintWindow` split instead, called before
 * and after its `await`s respectively.
 */
export function openPrintWindow(htmlDocument: string): boolean {
	const printWindow = window.open('', '_blank');
	if (!printWindow) {
		return false;
	}
	finishPrintWindow(printWindow, htmlDocument);
	return true;
}
