/**
 * One confirmed print, from its plan to the print dialog, shared by every binding. A binding
 * supplies its slide capture and says where its prints open; the order of the steps, the
 * cancelling and the choice between drawing and capturing a slide are the same for all.
 */
import type { PptxHandoutMaster } from 'ooxml-core/pptx';

import { exportAbortError } from '../render/export-progress';
import { linkedAbortController, openPendingPrint, printHtmlDocument } from './print-frame';
import type { PendingPrint } from './print-frame';
import { buildOutlinePrintJobDocument, buildRasterPrintJobDocument } from './print-job';
import type { PrintJobCapture, PrintJobPlan } from './print-job';
import { openPrintWindow } from './print-window';
import { pauseBetweenSlides, vectorPrintDocument, vectorPrintDocumentNow } from './vector-print';
import type { VectorPrintDeck, VectorPrintRun } from './vector-print';

/** A print surface of the host that waits for its document. */
export interface HostPendingPrint extends Pick<PendingPrint, 'print' | 'cancel'> {
	/** Aborts when the person closes the surface, if the host can tell. */
	readonly signal?: AbortSignal | undefined;
}

/** How a host opens prints itself. */
export interface HostPrintOpeners {
	/**
	 * Opens a finished document; `false` when it was blocked. Slides are drawn without awaiting
	 * for it, so that it runs inside the click: charts plainly, without the deck's table styles and
	 * fields. Notes, handouts and decks that cannot be drawn that way call it later, when a browser
	 * may block a window.
	 */
	readonly openPrintWindow?: ((htmlDocument: string) => boolean) | undefined;
	/**
	 * Opens the surface inside the click, before the document exists, and prints it later; `null`
	 * when it was blocked. It takes the place of `openPrintWindow`.
	 */
	readonly openPendingPrint?: ((preparingLabel: string) => HostPendingPrint | null) | undefined;
}

export interface PrintJobRun extends Pick<VectorPrintRun, 'onProgress' | 'signal'> {
	/** The translated `plan.title`. */
	readonly title: string;
	/** The translated text of a window that waits for its document. */
	readonly preparingLabel: string;
	readonly deck: VectorPrintDeck;
	/** A slide as a `data:image/...` URL; nothing for one that cannot be captured. */
	readonly capture: (slideIndex: number) => Promise<string | null | undefined>;
	/** Where prints open when the host does not open them: `frame` still takes a window on iOS. */
	readonly surface: 'window' | 'frame';
	readonly host?: HostPrintOpeners | undefined;
	readonly handoutMaster?: PptxHandoutMaster | undefined;
}

const BLOCKED_WARNING =
	'[PowerPointViewer] Print window was blocked by the browser. Allow popups for this site to print.';

/** The surface for a document that takes awaiting, opened now. */
function pendingSurface(run: PrintJobRun): PendingPrint | null {
	const { host, preparingLabel, signal } = run;
	if (host?.openPendingPrint) {
		const pending = host.openPendingPrint(preparingLabel);
		if (!pending) return null;
		const abort = linkedAbortController(signal);
		if (pending.signal?.aborted) abort.abort();
		pending.signal?.addEventListener('abort', () => abort.abort(), { once: true });
		return {
			signal: abort.signal,
			print: (html) => pending.print(html),
			cancel: () => pending.cancel(),
		};
	}
	if (host?.openPrintWindow) {
		return {
			signal: linkedAbortController(signal).signal,
			print: host.openPrintWindow,
			cancel: () => {},
		};
	}
	return openPendingPrint(preparingLabel, { inWindow: run.surface === 'window', signal });
}

function openFinished(run: PrintJobRun, html: string): boolean {
	const { host } = run;
	if (host?.openPendingPrint)
		return host.openPendingPrint(run.preparingLabel)?.print(html) ?? false;
	if (host?.openPrintWindow) return host.openPrintWindow(html);
	return run.surface === 'window' ? openPrintWindow(html) : printHtmlDocument(html);
}

/** The document of a plan that prints pictures of its slides; a slide without one is absent. */
async function capturedDocument(
	plan: PrintJobPlan,
	{ title, deck, capture, onProgress, handoutMaster }: PrintJobRun,
	signal: AbortSignal,
): Promise<string | undefined> {
	const captures: PrintJobCapture[] = [];
	const total = plan.slideIndices.length;
	for (const [position, slideIndex] of plan.slideIndices.entries()) {
		if (signal.aborted) throw exportAbortError();
		onProgress?.(position, total);
		await pauseBetweenSlides();
		if (signal.aborted) throw exportAbortError();
		const dataUrl = await capture(slideIndex);
		if (dataUrl) captures.push({ slideIndex, dataUrl });
	}
	if (signal.aborted) throw exportAbortError();
	onProgress?.(total, total);
	return captures.length > 0
		? buildRasterPrintJobDocument(plan, title, captures, deck.slides, handoutMaster)
		: undefined;
}

/**
 * Print `plan`. Call it inside the click, before any await: it opens the window first. `true`
 * when the document was handed to the print surface; `false` when that was blocked, when nothing
 * could be printed, or when the person closed the waiting window. An abort of `run.signal`
 * rejects with the shared `AbortError`.
 */
export async function runPrintJob(plan: PrintJobPlan, run: PrintJobRun): Promise<boolean> {
	const { title, deck, host } = run;
	if (run.signal?.aborted) throw exportAbortError();
	if (plan.output === 'outline') {
		const opened = openFinished(run, buildOutlinePrintJobDocument(plan, title, deck.slides));
		if (!opened) console.warn(BLOCKED_WARNING);
		return opened;
	}
	if (plan.output === 'vector' && host?.openPrintWindow && !host.openPendingPrint) {
		const html = vectorPrintDocumentNow(plan, title, deck);
		if (html !== undefined) return host.openPrintWindow(html);
	}
	const pending = pendingSurface(run);
	if (!pending) {
		console.warn(BLOCKED_WARNING);
		return false;
	}
	const { signal } = pending;
	try {
		const html =
			plan.output === 'vector'
				? await vectorPrintDocument(plan, title, deck, {
						signal,
						onProgress: run.onProgress,
						capture: run.capture,
					})
				: await capturedDocument(plan, run, signal);
		if (html !== undefined) return pending.print(html);
		pending.cancel();
		return false;
	} catch (error) {
		pending.cancel();
		if (signal.aborted && !run.signal?.aborted) return false;
		throw error;
	}
}
