/**
 * usePrintHandlers -- Print dialog and print-with-settings logic for
 * slides, notes, handouts, and outline layouts.
 *
 * What prints, through which path and under which window title is decided
 * once for every binding by the shared `planPrintJob`, and the shared
 * `runPrintJob` draws the slides (or captures the ones it cannot draw in full)
 * and opens the window. This hook keeps only its capture: a slide is shown on
 * the live stage and captured via html2canvas as a PNG data URL.
 */
import {
	createStageVisits,
	isExportAbortError,
	linkedContentView,
	PRINT_FAILURE_KEYS,
	planPrintJob,
	printJobRasterFallback,
	resolveImageResolutionScale,
	runPrintJob as runSharedPrintJob,
} from 'ooxml-ui/pptx';
import type { VectorPrintContext } from 'ooxml-ui/pptx';
import type { PptxData, PptxElement, PptxHandoutMaster, PptxSlide } from 'pptx-viewer-core';
import { useEffect, useRef, useState } from 'react';
import type { RefObject } from 'react';

import type { PrintSettings } from '../components/print-dialog-types';
import { useViewerOptionsContext } from '../components/viewer-options-context';
import { useTranslation } from '../i18n/use-translation';
import type { CanvasSize } from '../types';
import { captureSlidesAsPngDataUrls } from '../utils/export';
import { buildSaveSlides } from '../utils/template-editing';

/* ------------------------------------------------------------------ */
/*  Types                                                              */
/* ------------------------------------------------------------------ */

export interface UsePrintHandlersInput {
	/** The editable slides (template elements partitioned out, as the viewer state holds them). */
	slides: PptxSlide[];
	activeSlideIndex: number;
	canvasStageRef: RefObject<HTMLDivElement | null>;
	setActiveSlideIndex: React.Dispatch<React.SetStateAction<number>>;
	/** Slide size in CSS pixels: the vector slides are exported at it. */
	canvasSize: CanvasSize;
	/**
	 * The layout and master elements partitioned out of each slide, merged back
	 * for the vector export and the outline (`buildSaveSlides`).
	 */
	templateElementsBySlideId?: Record<string, PptxElement[]>;
	/** The deck's handout master, painted on every handouts page. */
	handoutMaster?: PptxHandoutMaster;
	/** The deck's theme, table styles and field values, for the vector export. */
	printContext?: VectorPrintContext;
	/** This viewer draws the deck's linked web content; it is withheld from the export otherwise. */
	linkedContentAllowed?: boolean;
	/** @deprecated Pass `canvasSize` and `handoutMaster`; only its `handoutMaster` is still read. */
	pptxData?: PptxData;
}

export interface PrintHandlersResult {
	handlePrint: () => void;
	handlePrintWithSettings: (settings: PrintSettings) => Promise<void>;
	handlePrintSvg: (settings: PrintSettings) => Promise<void>;
	isPrintDialogOpen: boolean;
	setIsPrintDialogOpen: React.Dispatch<React.SetStateAction<boolean>>;
}

/* ------------------------------------------------------------------ */
/*  Hook                                                               */
/* ------------------------------------------------------------------ */

export function usePrintHandlers(input: UsePrintHandlersInput): PrintHandlersResult {
	const { slides, activeSlideIndex, canvasStageRef, setActiveSlideIndex, canvasSize } = input;
	const handoutMaster = input.handoutMaster ?? input.pptxData?.handoutMaster;
	const [isPrintDialogOpen, setIsPrintDialogOpen] = useState(false);
	/** The print in progress; a new one, or the end of the viewer, stops it. */
	const runningRef = useRef<AbortController | undefined>(undefined);
	useEffect(() => () => runningRef.current?.abort(), []);
	/** The slide on screen now, for prints that outlive the render that started them. */
	const activeRef = useRef(activeSlideIndex);
	useEffect(() => {
		activeRef.current = activeSlideIndex;
	}, [activeSlideIndex]);
	const [stage] = useState(() => createStageVisits(() => activeRef.current, setActiveSlideIndex));
	const { t } = useTranslation();
	const viewerOptions = useViewerOptionsContext();
	// Options > Advanced > "High quality" raster scale for the capture path,
	// composed with Options > Advanced > Image Size/Quality's own resolution
	// scale so the two settings multiply rather than fight each other.
	const printRasterScale =
		(viewerOptions.advanced.printHighQuality ? 4 : 3) * resolveImageResolutionScale(viewerOptions);

	const handlePrint = () => {
		setIsPrintDialogOpen(true);
	};

	/** The complete slides (template elements merged back) the plan prints from. */
	const deckSlides = (): PptxSlide[] =>
		linkedContentView(
			input.templateElementsBySlideId
				? buildSaveSlides(slides, input.templateElementsBySlideId)
				: slides,
			input.linkedContentAllowed === true,
		);

	const plan = (settings: PrintSettings, deck: PptxSlide[]) =>
		planPrintJob(settings, {
			slides: deck,
			activeSlideIndex: stage.current(),
			// Options > Advanced > "Print hidden slides".
			includeHiddenSlides: viewerOptions.advanced.printHiddenSlides,
		});

	/** Runs a planned job; called inside the click, before any await, so its window can open. */
	const runPrintJob = async (settings: PrintSettings, vector: boolean) => {
		setIsPrintDialogOpen(false);
		const deck = deckSlides();
		const planned = plan(settings, deck);
		if (!planned.ok) {
			return;
		}
		const job = vector ? planned : printJobRasterFallback(planned);
		runningRef.current?.abort();
		const running = new AbortController();
		runningRef.current = running;
		try {
			await stage.during(() =>
				runSharedPrintJob(job, {
					title: t(job.title.key, job.title.params),
					preparingLabel: t('pptx.print.preparingToPrint'),
					failureLabel: (slide, failure) => t(PRINT_FAILURE_KEYS[failure], { slide }),
					deck: { ...input.printContext, slides: deck, size: canvasSize },
					// Not flicker-free: each slide is shown; `stage` restores the one before at the end.
					capture: async (slideIndex) => {
						if (!canvasStageRef.current) {
							return undefined;
						}
						const [capture] = await stage.visit(slideIndex, () =>
							captureSlidesAsPngDataUrls(
								canvasStageRef,
								[slideIndex],
								setActiveSlideIndex,
								undefined,
								{ scale: printRasterScale },
							),
						);
						return capture?.dataUrl;
					},
					surface: 'window',
					handoutMaster,
					signal: running.signal,
				}),
			);
		} catch (err) {
			if (!isExportAbortError(err)) {
				console.error('[PowerPointViewer] Print layout failed:', err);
			}
		}
	};

	/** Single entry point for the "Print" button inside `PrintDialog`. */
	const handlePrintSvg = (settings: PrintSettings) => runPrintJob(settings, true);

	/**
	 * Public entry point for the raster path on its own (kept for API
	 * back-compat; `PrintDialog` itself goes through `handlePrintSvg`). Full-page
	 * slides are captured here too, never exported as SVG.
	 */
	const handlePrintWithSettings = (settings: PrintSettings) => runPrintJob(settings, false);

	return {
		handlePrint,
		handlePrintWithSettings,
		handlePrintSvg,
		isPrintDialogOpen,
		setIsPrintDialogOpen,
	};
}
