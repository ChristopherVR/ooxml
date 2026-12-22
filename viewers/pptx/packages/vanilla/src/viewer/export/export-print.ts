import type { HostPrintOpeners, PrintSettings } from 'ooxml-ui/pptx';
import {
	buildSaveSlides,
	linkedContentView,
	planPrintJob,
	PRINT_FAILURE_KEYS,
	runPrintJob,
} from 'ooxml-ui/pptx';

import { createTranslator } from '../i18n';
import type { ExportCaptureDeps, ExportProgress } from './export-types';

/**
 * Print for the vanilla binding. The shared `planPrintJob` decides what prints
 * (range, current slide, hidden slides), through which path and under which
 * window title, and the shared `runPrintJob` draws or captures the slides and
 * opens the window. Only the capture and the options live here.
 */

/**
 * Open a print window for a complete HTML document and trigger printing.
 * Returns `false` when the window could not be opened (popup blocker).
 */
export type OpenPrintWindow = (htmlDocument: string) => boolean;

/**
 * Options for `print`: any subset of the shared `PrintSettings` (unspecified
 * fields fall back to `DEFAULT_PRINT_SETTINGS`, i.e. all slides, landscape,
 * full colour) plus progress/abort and a print-window override.
 */
export interface PrintOptions extends Partial<PrintSettings> {
	/** Rasterisation progress callback: `(currentSlide, totalSlidesToPrint)`. */
	onProgress?: ExportProgress;
	/** Abort before the document prints; checked before each slide. Closes a waiting window. */
	signal?: AbortSignal;
	/**
	 * Override how the assembled document is opened (e.g. write it into a
	 * hidden iframe). Popup-blocker caveat: the default opener uses
	 * `window.open`, which browsers typically only allow inside a user
	 * gesture, so call `print()` from a click handler; when the popup is
	 * blocked the returned promise resolves `false`. It is called inside the
	 * click with slides drawn on the spot (charts plainly, without table styles
	 * and field values); notes, handouts and decks that cannot be drawn that way
	 * reach it later. `openPendingPrint` has neither limit.
	 */
	openPrintWindow?: OpenPrintWindow;
	/**
	 * Open your own surface inside the click and print the document once it is
	 * ready; `null` when it was blocked. Takes the place of `openPrintWindow`.
	 */
	openPendingPrint?: HostPrintOpeners['openPendingPrint'];
}

/**
 * Assemble the printable HTML document for the (validated) settings and open
 * it in a print window. Resolves `true` when the window opened, `false` when
 * it was blocked, the person closed it or nothing matched the slide range.
 * Throws the shared `AbortError` when `signal` aborts.
 */
export async function runPrint(
	deps: ExportCaptureDeps,
	options: PrintOptions = {},
): Promise<boolean> {
	const { onProgress, signal, openPrintWindow, openPendingPrint, ...settings } = options;
	const state = deps.store.get();
	// The store keeps layout and master elements apart from each slide; the
	// vector export and the outline need the complete slides.
	const slides = linkedContentView(
		buildSaveSlides(state.slides, state.templateElementsBySlideId),
		deps.getLinkedContentAllowed?.() === true,
	);
	const plan = planPrintJob(settings, {
		slides,
		activeSlideIndex: state.currentSlide,
		includeHiddenSlides: deps.getIncludeHiddenSlides?.() ?? false,
	});
	if (!plan.ok) {
		return false;
	}
	const t = deps.getTranslator?.() ?? createTranslator();
	// Options > Advanced > "High quality" raster scale for the capture path,
	// composed on top of the host's own baseline (2x * Options > Advanced >
	// Image Size/Quality) scale.
	const printScaleMultiplier = deps.getPrintHighQuality?.() ? 2 : 1;
	return await runPrintJob(plan, {
		title: t(plan.title.key, plan.title.params),
		preparingLabel: t('pptx.print.preparingToPrint'),
		failureLabel: (slide, failure) => t(PRINT_FAILURE_KEYS[failure], { slide }),
		deck: {
			theme: state,
			tableStyleMap: state.tableStyleMap,
			headerFooter: state.headerFooter,
			customProperties: state.customProperties,
			firstSlideNumber: state.firstSlideNumber,
			slides,
			size: state.canvasSize,
		},
		capture: async (slideIndex) =>
			(await deps.rasterizeSlide(slideIndex, printScaleMultiplier)).toDataURL('image/png'),
		surface: 'window',
		host: { openPrintWindow, openPendingPrint },
		handoutMaster: state.handoutMaster,
		onProgress,
		signal,
	});
}
