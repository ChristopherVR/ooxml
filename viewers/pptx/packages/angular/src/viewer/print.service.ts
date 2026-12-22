/**
 * PrintService: print orchestration for the Angular viewer.
 *
 * The shared print job plan (`planPrintJob` in `ooxml-ui/pptx`) decides what
 * prints, through which path and under which window title, and the shared
 * `runPrintJob` draws or captures the slides and opens the window.
 *
 * Slide capture is decoupled from rendering: the host viewer passes a
 * `captureSlide(index)` callback that flips the live stage to `index` and
 * rasterises it (typically via {@link ExportService.renderElement} +
 * `canvas.toDataURL`). The viewer owns the one reused stage node, so capture
 * must be sequential, exactly as the React raster path does.
 *
 * Dialog open/close state and the active settings are exposed as signals so
 * the toolbar and dialog component can bind to them directly.
 *
 * Provide at the component level so its lifetime tracks the host viewer:
 * `@Component({ providers: [PrintService] })`.
 */

import { DestroyRef, Injectable, inject, signal } from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import {
	DEFAULT_CANVAS_HEIGHT,
	DEFAULT_CANVAS_WIDTH,
	isExportAbortError,
	PRINT_FAILURE_KEYS,
	planPrintJob,
	runPrintJob,
} from 'ooxml-ui/pptx';
import type { VectorPrintContext } from 'ooxml-ui/pptx';
import type { PptxHandoutMaster, PptxSlide } from 'pptx-viewer-core';

import { DEFAULT_PRINT_SETTINGS, validatePrintSettings } from './print-helpers';
import type { PrintSettings } from './print-helpers';
import { ViewerCustomizationService } from './viewer-customization.service';

/**
 * Captures the slide at `index` (zero-based) to a PNG `data:` URL. The viewer
 * supplies this: it flips the live stage to `index` and rasterises it.
 * Returning `null`/empty for a slide skips it.
 */
export type CaptureSlideFn = (index: number) => Promise<string | null>;

@Injectable()
export class PrintService {
	private readonly translate = inject(TranslateService);
	private readonly customization = inject(ViewerCustomizationService, { optional: true });
	/** The print in progress; a new one, or the end of the viewer, stops it. */
	private running: AbortController | undefined;

	constructor() {
		inject(DestroyRef, { optional: true })?.onDestroy(() => this.running?.abort());
	}

	/** Whether the print dialog is currently open. */
	readonly isDialogOpen = signal(false);

	/** The current (validated) print settings. */
	readonly settings = signal<PrintSettings>({ ...DEFAULT_PRINT_SETTINGS });

	/** Open the print dialog (a no-op when the host removed the `print` dialog). */
	openDialog(): void {
		if (this.customization?.dialogAvailable('print') !== false) {
			this.isDialogOpen.set(true);
		}
	}

	/** Close the print dialog. */
	closeDialog(): void {
		this.isDialogOpen.set(false);
	}

	/**
	 * Validate + store settings against the slide count. Returns the resolved
	 * settings so callers can use them immediately.
	 */
	updateSettings(partial: Partial<PrintSettings>, slideCount: number): PrintSettings {
		const resolved = validatePrintSettings({ ...this.settings(), ...partial }, slideCount);
		this.settings.set(resolved);
		return resolved;
	}

	/**
	 * Run the full print flow for the given settings. What prints, through
	 * which path and under which window title is decided by the shared
	 * `planPrintJob`; the shared `runPrintJob` does the rest.
	 *
	 * Outline and full-page slides need no rasterisation (the slides are core
	 * SVG; one that the export cannot draw in full is captured instead). Notes and
	 * handouts call `captureSlide` sequentially and skip slides without a capture.
	 *
	 * @returns `true` if the document went to a print window, `false` if that was
	 *          blocked or closed, or there was nothing to print.
	 */
	async print(
		rawSettings: PrintSettings,
		slides: PptxSlide[],
		activeSlideIndex: number,
		captureSlide: CaptureSlideFn,
		slideSize: Readonly<{ width: number; height: number }> = {
			width: DEFAULT_CANVAS_WIDTH,
			height: DEFAULT_CANVAS_HEIGHT,
		},
		/** Options > Advanced > "Print hidden slides". Defaults to PowerPoint's own default (excluded). */
		includeHiddenSlides = false,
		/**
		 * The deck's handout master, consumed for its background, header/footer/
		 * date/page-number placeholders, and (when authored) positioned slide
		 * rects, in the `handouts` print mode. Optional and defaulted to
		 * `undefined` so existing callers keep printing the bare grid.
		 */
		handoutMaster?: PptxHandoutMaster,
		/** The deck's theme, table styles and field values, for the vector export. */
		context: VectorPrintContext = {},
	): Promise<boolean> {
		this.closeDialog();

		const plan = planPrintJob(rawSettings, { slides, activeSlideIndex, includeHiddenSlides });
		if (!plan.ok) {
			return false;
		}
		this.running?.abort();
		this.running = new AbortController();
		try {
			return await runPrintJob(plan, {
				title: this.translate.instant(plan.title.key, plan.title.params),
				preparingLabel: this.translate.instant('pptx.print.preparingToPrint'),
				failureLabel: (slide, failure) =>
					this.translate.instant(PRINT_FAILURE_KEYS[failure], { slide }),
				deck: { ...context, slides, size: slideSize },
				capture: captureSlide,
				surface: 'window',
				handoutMaster,
				signal: this.running.signal,
			});
		} catch (error) {
			if (isExportAbortError(error)) {
				return false;
			}
			throw error;
		}
	}
}
