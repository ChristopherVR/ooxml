import {
	DEFAULT_VIEWER_OPTIONS,
	isExportAbortError,
	PRINT_FAILURE_KEYS,
	planPrintJob,
	runPrintJob,
} from 'ooxml-ui/pptx';
import type { HostPrintOpeners, VectorPrintContext } from 'ooxml-ui/pptx';
import type { PptxHandoutMaster, PptxSlide } from 'pptx-viewer-core';
import { getCurrentScope, inject, onScopeDispose, ref } from 'vue';
import type { Ref } from 'vue';

import type { PrintSettings } from '../components/print-dialog-types';
import type { CanvasSize } from '../types';
import { useSafeTranslate } from './useSafeTranslate';
import { ViewerOptionsKey } from './useViewerOptionsStore';

/**
 * usePrint: print-dialog state + the print-with-settings flow for the Vue
 * viewer. What prints, through which path and under which (translated) window
 * title is decided by the shared `planPrintJob`, and the shared `runPrintJob`
 * draws or captures the slides and opens the window; this composable keeps
 * only its capture.
 *
 * The DOM-touching pieces are injected so the composable is unit-testable with
 * mocks, exactly like `useExport` injects `rasterizeSlide`:
 *  - `rasterizeSlide(index)` rasterises one slide to a canvas (the host owns the
 *    off-screen `SlideStage` + `html2canvas-pro` integration).
 *  - `openPrintWindow(html)` or `openPendingPrint(label)` opens a print surface of
 *    the host; a window is opened by default.
 */

/**
 * Rasterise the slide at `index` to a canvas. Host-supplied (DOM-coupled).
 * `scaleMultiplier` (default 1) is an extra factor the Print dialog's
 * notes/handouts raster path applies on top of the host's own baseline scale
 * when Options > Advanced > "High quality" is on.
 */
export type RasterizeSlide = (
	index: number,
	scaleMultiplier?: number,
) => Promise<HTMLCanvasElement>;

/**
 * Open a print window for a complete HTML document and trigger printing.
 * Returns `false` if the window was blocked (e.g. popup blocker).
 */
export type OpenPrintWindow = (htmlDocument: string) => boolean;

export interface UsePrintOptions {
	slides: Ref<PptxSlide[]>;
	activeSlideIndex: Ref<number>;
	rasterizeSlide: RasterizeSlide;
	/** Native presentation dimensions used for vector slide printing. */
	slideSize?: Ref<CanvasSize>;
	/** Override the print-window opener (defaults to a `window.open` impl). */
	openPrintWindow?: OpenPrintWindow;
	/** Opens the surface inside the click and prints the document later; replaces `openPrintWindow`. */
	openPendingPrint?: HostPrintOpeners['openPendingPrint'];
	/**
	 * The deck's handout master, consumed for its background, header/footer/
	 * date/page-number placeholders, and (when authored) positioned slide
	 * rects, in the `handouts` print mode.
	 */
	handoutMaster?: Ref<PptxHandoutMaster | undefined>;
	/** The deck's theme, table styles and field values, for the vector export. */
	printContext?: () => VectorPrintContext;
	/** False while the host removed the Print dialog (UI customisation); opening is a no-op. */
	canOpen?: () => boolean;
}

export interface UsePrintResult {
	/** Whether the print dialog is open. */
	isPrintDialogOpen: Ref<boolean>;
	/** Open the print dialog (the toolbar print button). */
	openPrintDialog: () => void;
	/** Close the print dialog without printing. */
	closePrintDialog: () => void;
	/** Run the print flow for the confirmed settings (closes the dialog first). */
	print: (settings: PrintSettings) => Promise<void>;
}

export function usePrint(options: UsePrintOptions): UsePrintResult {
	const { slides, activeSlideIndex, rasterizeSlide } = options;
	const slideSize = options.slideSize ?? ref<CanvasSize>({ width: 960, height: 540 });
	const t = useSafeTranslate();
	const injectedViewerOptions = inject(ViewerOptionsKey, undefined);

	const isPrintDialogOpen = ref(false);

	function openPrintDialog(): void {
		if (options.canOpen?.() === false) {
			return;
		}
		isPrintDialogOpen.value = true;
	}

	function closePrintDialog(): void {
		isPrintDialogOpen.value = false;
	}

	/** The print in progress; a new one, or the end of the viewer, stops it. */
	let running: AbortController | undefined;
	if (getCurrentScope()) {
		onScopeDispose(() => running?.abort());
	}

	async function print(settings: PrintSettings): Promise<void> {
		isPrintDialogOpen.value = false;

		const slideList = slides.value;
		const viewerOptions = injectedViewerOptions?.value ?? DEFAULT_VIEWER_OPTIONS;
		const plan = planPrintJob(settings, {
			slides: slideList,
			activeSlideIndex: activeSlideIndex.value,
			includeHiddenSlides: viewerOptions.advanced.printHiddenSlides,
		});
		if (!plan.ok) {
			return;
		}
		running?.abort();
		running = new AbortController();
		// Options > Advanced > "High quality" raster scale, composed on top of
		// the host's own baseline (2x * Options > Advanced > Image Size/Quality).
		const printScaleMultiplier = viewerOptions.advanced.printHighQuality ? 2 : 1;
		try {
			await runPrintJob(plan, {
				title: t(plan.title.key, plan.title.params),
				preparingLabel: t('pptx.print.preparingToPrint'),
				failureLabel: (slide, failure) => t(PRINT_FAILURE_KEYS[failure], { slide }),
				deck: { ...options.printContext?.(), slides: slideList, size: slideSize.value },
				capture: async (slideIndex) =>
					(await rasterizeSlide(slideIndex, printScaleMultiplier)).toDataURL('image/png'),
				surface: 'window',
				host: options,
				handoutMaster: options.handoutMaster?.value,
				signal: running.signal,
			});
		} catch (err) {
			if (!isExportAbortError(err)) {
				console.error('[PowerPointViewer] Print layout failed:', err);
			}
		}
	}

	return { isPrintDialogOpen, openPrintDialog, closePrintDialog, print };
}
