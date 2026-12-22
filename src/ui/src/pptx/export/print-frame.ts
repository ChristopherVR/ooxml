/**
 * Print one complete HTML document (the notes page, or a binding's print job) without leaving
 * the page, shared by every binding.
 *
 * Desktop browsers print a hidden same-origin iframe. iOS and iPadOS do not: `print()` on an
 * iframe's window prints the parent page there, so WebKit on those devices gets a new window
 * instead, opened synchronously so it stays inside the user's click (see `print-window.ts`).
 */
import { currentWebKitEnvironment, isIosWebKit } from '../render/webkit-engine';
import type { WebKitEnvironment } from '../render/webkit-engine';
import {
	finishPrintWindow,
	openPendingPrintWindow,
	openPrintWindow,
	printLoadWaitMs,
	printWhenFontsReady,
} from './print-window';

/** How long the hidden print iframe survives if `afterprint` never fires. */
export const PRINT_FRAME_FALLBACK_TTL_MS = 60_000;

/** Options for {@link printHtmlDocument}. */
export interface PrintHtmlOptions {
	/** The document the hidden iframe is mounted in (defaults to `document`). */
	doc?: Document;
	/** The browser to decide for (defaults to `navigator`); a test seam. */
	env?: WebKitEnvironment;
}

/** Whether this browser must print through a window rather than an iframe (iOS and iPadOS). */
export function printNeedsWindow(env: WebKitEnvironment | undefined = currentWebKitEnvironment()) {
	return isIosWebKit(env);
}

/**
 * Print `htmlDocument`. Returns `false` when the print surface could not be opened (on iOS, a
 * blocked popup), so the caller can tell the user to allow popups.
 */
export function printHtmlDocument(htmlDocument: string, options: PrintHtmlOptions = {}): boolean {
	if (printNeedsWindow(options.env ?? currentWebKitEnvironment())) {
		return openPrintWindow(htmlDocument);
	}
	return printInHiddenFrame(options.doc ?? document, htmlDocument);
}

/** A print whose document is still being put together. */
export interface PendingPrint {
	/** Aborts when the person closes the window that waits for the document, or the caller aborts. */
	readonly signal: AbortSignal;
	/** Print the finished document; `false` when the surface is gone or could not be opened. */
	print(htmlDocument: string): boolean;
	/** Give up: closes the window that waits for the document, if there is one. */
	cancel(): void;
}

/** Options for {@link openPendingPrint}. */
export interface PendingPrintOptions extends PrintHtmlOptions {
	/** Wait in a window on every browser, not only where a frame cannot print. */
	inWindow?: boolean | undefined;
	/** The caller's own cancellation. */
	signal?: AbortSignal | undefined;
}

/** How often the waiting window is looked at: a closed window sends no event to its opener. */
const CLOSED_LOOK_MS = 500;

/** A controller that also aborts with `signal`. */
export function linkedAbortController(signal: AbortSignal | undefined): AbortController {
	const controller = new AbortController();
	if (signal?.aborted) controller.abort();
	else signal?.addEventListener('abort', () => controller.abort(), { signal: controller.signal });
	return controller;
}

/**
 * Like {@link printHtmlDocument} for a document that takes awaiting: called inside the click, it
 * opens the window right away where one is needed (iOS, or `inWindow`), with `preparingLabel` in
 * it. `null` when that window was blocked.
 */
export function openPendingPrint(
	preparingLabel: string,
	options: PendingPrintOptions = {},
): PendingPrint | null {
	const abort = linkedAbortController(options.signal);
	const { signal } = abort;
	if (!options.inWindow && !printNeedsWindow(options.env ?? currentWebKitEnvironment())) {
		return { signal, print: (html) => printHtmlDocument(html, options), cancel: () => {} };
	}
	const pending = openPendingPrintWindow(preparingLabel);
	if (!pending) return null;
	const look = setInterval(() => {
		if (!pending.closed) return;
		clearInterval(look);
		abort.abort();
	}, CLOSED_LOOK_MS);
	return {
		signal,
		print: (html) => {
			clearInterval(look);
			if (pending.closed) return false;
			finishPrintWindow(pending, html);
			return true;
		},
		cancel: () => {
			clearInterval(look);
			pending.close();
		},
	};
}

/**
 * Mount the document in a hidden same-origin iframe (through `srcdoc`, no `document.write`) and
 * print it once loaded. The frame may show modal dialogs (print) but runs no scripts, and it is
 * removed after `afterprint`, or after {@link PRINT_FRAME_FALLBACK_TTL_MS} where that never fires.
 */
function printInHiddenFrame(doc: Document, htmlDocument: string): boolean {
	const body = doc.body;
	if (!body) return false;
	const frame = doc.createElement('iframe');
	frame.setAttribute('aria-hidden', 'true');
	frame.setAttribute('sandbox', 'allow-same-origin allow-modals');
	frame.style.cssText =
		'position:fixed;right:0;bottom:0;width:0;height:0;border:0;visibility:hidden';
	const remove = () => frame.remove();
	frame.addEventListener(
		'load',
		() => {
			const win = frame.contentWindow;
			if (!win) {
				remove();
				return;
			}
			win.addEventListener('afterprint', () => setTimeout(remove, 500), { once: true });
			printWhenFontsReady(frame.contentDocument ?? undefined, () => {
				win.focus();
				win.print();
			});
		},
		{ once: true },
	);
	frame.srcdoc = htmlDocument;
	body.appendChild(frame);
	setTimeout(remove, PRINT_FRAME_FALLBACK_TTL_MS + printLoadWaitMs(htmlDocument.length));
	return true;
}
