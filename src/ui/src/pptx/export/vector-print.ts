/**
 * The vector pages of a print job, shared by every binding.
 *
 * The slides are drawn by the core's deck SVG export with what the deck knows: its theme, table
 * styles, header and footer fields and pictures. A picture held at a `blob:` address of this page
 * is written into the document, which is printed in another window or frame.
 */
import { deckSvgLeftOut, exportDeckSvg } from 'ooxml-core/pptx';
import type { PptxData, PptxSlide } from 'ooxml-core/pptx';

import { exportAbortError } from '../render/export-progress';
import { buildVectorPrintJobDocument } from './print-job';
import type { PrintJobPlan, PrintJobSlideSize } from './print-job';

/** What the whole job may take before the slides are captured instead. */
const TIME_LIMIT_MS = 2 * 60_000;
const MAX_CHARACTERS = 256 * 1024 * 1024;

type DeckParts = Pick<
	PptxData,
	| 'theme'
	| 'themeColorMap'
	| 'tableStyleMap'
	| 'headerFooter'
	| 'customProperties'
	| 'firstSlideNumber'
>;

/** The parts of the deck that slides are drawn with; what the binding does not know is left out. */
export type VectorPrintContext = {
	readonly [Part in keyof DeckParts]?: DeckParts[Part] | undefined;
};

export interface VectorPrintDeck extends VectorPrintContext {
	/** The complete slides, in deck order (see `PrintJobDeck.slides`). */
	readonly slides: readonly PptxSlide[];
	readonly size: PrintJobSlideSize;
}

export interface VectorPrintRun {
	/** `(slides drawn, slides to print)`. */
	readonly onProgress?: ((current: number, total: number) => void) | undefined;
	/** Checked before each slide; an abort rejects with the shared `AbortError`. */
	readonly signal?: AbortSignal | undefined;
}

/**
 * The printable document of a `vector` plan, or `undefined` when the slides have to be captured
 * instead (`printJobRasterFallback`): the export failed, or it had to leave out something the
 * screen shows, such as a linked picture. It awaits, so open the print window first.
 */
export async function vectorPrintDocument(
	plan: PrintJobPlan,
	title: string,
	deck: VectorPrintDeck,
	{ onProgress, signal }: VectorPrintRun = {},
): Promise<string | undefined> {
	const { slides, size, ...context } = deck;
	const data = {
		...context,
		slides: [...slides],
		width: size.width,
		height: size.height,
	} as PptxData;
	const total = plan.slideIndices.length;
	const deadline = Date.now() + TIME_LIMIT_MS;
	const now = new Date();
	const pages: string[] = [];
	let characters = 0;
	try {
		for (const [position, index] of plan.slideIndices.entries()) {
			if (signal?.aborted) throw exportAbortError();
			onProgress?.(position, total);
			const { svgs, warnings } = await exportDeckSvg(data, {
				slideIndices: [index],
				includeHidden: true,
				now,
				timeLimitMs: deadline - Date.now(),
			});
			const leftOut = warnings.find(deckSvgLeftOut);
			if (leftOut) throw new Error(leftOut.message);
			for (const svg of svgs) {
				characters += svg.length;
				pages.push(svg);
			}
			if (characters > MAX_CHARACTERS) throw new Error('The slides are too large to print as SVG.');
		}
		if (signal?.aborted) throw exportAbortError();
		onProgress?.(total, total);
		return buildVectorPrintJobDocument(plan, title, pages, size);
	} catch (error) {
		if (signal?.aborted) throw error;
		console.warn('[PowerPointViewer] SVG print failed, falling back to raster:', error);
		return undefined;
	}
}
