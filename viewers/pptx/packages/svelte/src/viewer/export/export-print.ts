import type {
	CanvasSize,
	HostPrintOpeners,
	PrintSettings,
	VectorPrintContext,
	VectorPrintRun,
} from 'ooxml-ui/pptx';
import { planPrintJob, PRINT_FAILURE_KEYS, printHtmlDocument, runPrintJob } from 'ooxml-ui/pptx';
import type { PptxHandoutMaster, PptxSlide } from 'pptx-viewer-core';

import { createTranslator } from '../../i18n/translator';
import type { Translator } from '../../i18n/translator';
import type { RasterizeSlide } from './export-controller.svelte';

/**
 * Print flow: the shared `planPrintJob` decides what prints (range, current
 * slide, hidden slides), through which path and under which window title, and
 * the shared `runPrintJob` draws or captures the slides and opens the print
 * surface. This module (the Svelte counterpart of Vue's `usePrint`) keeps
 * only its capture and its options.
 *
 * **Print surface / popup-blocker caveats:** the default opener renders the
 * document into a hidden same-origin `<iframe srcdoc>` and calls
 * `contentWindow.print()`, so no popup window is involved and popup blockers
 * cannot interfere (`document.write` is avoided too). iOS and iPadOS print the
 * parent page for an iframe, so there it opens a print window instead, before it
 * draws or captures the slides. A host that prefers a
 * visible print window can inject its own {@link OpenPrintWindow} via the
 * controller deps, or an `openPendingPrint` that opens its surface before the
 * document exists; note that a `window.open`-based opener only succeeds inside
 * a user gesture (a click handler) and returns `null` under popup blockers,
 * in which case it should report `false` so the flow resolves `false` and the
 * host can surface "allow popups for this site" guidance.
 */

/**
 * Options for the print flow: any subset of the shared print settings, with progress and
 * cancelling. An abort of `signal` rejects with the shared `AbortError`.
 */
export type PrintOptions = Partial<PrintSettings> & Pick<VectorPrintRun, 'onProgress' | 'signal'>;

/**
 * Render a complete HTML document into a print surface and trigger printing.
 * Returns `false` when the surface could not be opened (e.g. a custom
 * `window.open`-based opener hit a popup blocker).
 */
export type OpenPrintWindow = (htmlDocument: string) => boolean;

/** Injected dependencies (kept DOM-light for unit tests). */
export interface PrintDeps {
	/** Live slide list; read fresh on every call. */
	getSlides(): PptxSlide[];
	/** Active slide index (0-based); target of the `current` slide range. */
	getCurrent(): number;
	/** Live slide dimensions used by the core SVG exporter. */
	getCanvasSize(): CanvasSize;
	rasterizeSlide: RasterizeSlide;
	/** Print-surface opener override (test seam / host popup handling). */
	openPrintWindow?: OpenPrintWindow;
	/** Opens the surface inside the click and prints the document later; replaces `openPrintWindow`. */
	openPendingPrint?: HostPrintOpeners['openPendingPrint'];
	/** Options > Advanced > "Print hidden slides". Defaults to `false` (excluded), matching PowerPoint. */
	getIncludeHiddenSlides?(): boolean;
	/** Options > Advanced > "High quality" raster scale for the print fallback path. */
	getPrintHighQuality?(): boolean;
	/**
	 * The deck's handout master, consumed for its background, header/footer/
	 * date/page-number placeholders, and (when authored) positioned slide
	 * rects, in the `handouts` print mode.
	 */
	getHandoutMaster?(): PptxHandoutMaster | undefined;
	/** The deck's theme, table styles and field values, for the vector export. */
	getPrintContext?(): VectorPrintContext | undefined;
	/** Live translator for the print window title. English when omitted. */
	getTranslator?(): Translator;
}

/**
 * Default opener: the shared `printHtmlDocument`, which mounts the document in a hidden
 * same-origin iframe (via `srcdoc`, no `document.write`) and prints it once loaded, removing the
 * frame after `afterprint`. iOS and iPadOS print the parent page for an iframe, so there it opens
 * a print window instead and returns `false` when that popup is blocked.
 */
export function defaultOpenPrintWindow(htmlDocument: string): boolean {
	return printHtmlDocument(htmlDocument);
}

/**
 * Run the print flow for the given (partial) settings. Resolves `true` when
 * the print surface opened, `false` when there was nothing to print or the
 * opener reported failure (see the popup-blocker caveats above).
 */
export async function printSlides(deps: PrintDeps, options: PrintOptions = {}): Promise<boolean> {
	const { onProgress, signal, ...settings } = options;
	const slides = deps.getSlides();
	const plan = planPrintJob(settings, {
		slides,
		activeSlideIndex: deps.getCurrent(),
		includeHiddenSlides: deps.getIncludeHiddenSlides?.() ?? false,
	});
	if (!plan.ok) {
		return false;
	}
	const t = deps.getTranslator?.() ?? createTranslator(() => 'en');
	// Options > Advanced > "High quality" raster scale for the capture path,
	// composed on top of the host's own baseline (2x * Options > Advanced >
	// Image Size/Quality) scale.
	const printScaleMultiplier = deps.getPrintHighQuality?.() ? 2 : 1;
	return await runPrintJob(plan, {
		title: t(plan.title.key, plan.title.params),
		preparingLabel: t('pptx.print.preparingToPrint'),
		failureLabel: (slide, failure) => t(PRINT_FAILURE_KEYS[failure], { slide }),
		deck: { ...deps.getPrintContext?.(), slides, size: deps.getCanvasSize() },
		capture: async (slideIndex) =>
			(await deps.rasterizeSlide(slideIndex, printScaleMultiplier)).toDataURL('image/png'),
		surface: 'frame',
		host: { openPrintWindow: deps.openPrintWindow, openPendingPrint: deps.openPendingPrint },
		handoutMaster: deps.getHandoutMaster?.(),
		onProgress,
		signal,
	});
}
