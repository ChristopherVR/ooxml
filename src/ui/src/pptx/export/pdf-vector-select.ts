/**
 * Which slides a vector PDF holds for the viewer's Save as PDF:
 * hidden slides are left out unless asked for, a range counts every slide (hidden ones
 * included).
 */
import { selectPptxPdfSlides } from 'ooxml-core/pptx/ui';
import type { PptxPdfLayout } from 'ooxml-core/pptx/pdf-export';
import type { PptxCoreProperties, PptxNotesMaster } from 'ooxml-core/pptx';

/** Which slides to export. */
export interface PdfSlideSelection {
	/** Include slides marked hidden. Default `false`, as PowerPoint's "Include hidden slides". */
	includeHiddenSlides?: boolean;
	/** First slide, 1-based, inclusive. Default 1. */
	from?: number;
	/** Last slide, 1-based, inclusive. Default the last slide. */
	to?: number;
	/** Explicit 0-based slide indexes (current slide, a selection); overrides `from`/`to`. */
	slideIndexes?: readonly number[];
	/** Ordered 0-based targets of a custom show; repeated slides remain distinct pages. */
	orderedSlideIndexes?: readonly number[];
	/** Save as PDF > Optimize for: `minimumSize` downsamples and recompresses pictures (150 ppi). */
	optimizeFor?: 'standard' | 'minimumSize';
	publication?: {
		layout?: PptxPdfLayout;
		notesMaster?: PptxNotesMaster;
		paper?: { width: number; height: number };
		includeProperties?: boolean;
		properties?: PptxCoreProperties;
		tagged?: boolean;
		outline?: boolean;
		pictures?: boolean;
		pdfA?: boolean;
	};
}

/** The most pages one export writes. */
export const MAX_PDF_SLIDES = 2000;

/** The 0-based indexes in deck order, or in an explicitly chosen show's order. */
export function selectPdfSlides(
	slides: readonly { hidden?: boolean }[],
	selection: PdfSlideSelection = {},
): number[] {
	const count = slides.length;
	const { includeHiddenSlides, slideIndexes, orderedSlideIndexes } = selection;
	if (orderedSlideIndexes) {
		return orderedSlideIndexes
			.filter(
				(index) =>
					Number.isInteger(index) &&
					index >= 0 &&
					index < count &&
					(includeHiddenSlides || !slides[index]?.hidden),
			)
			.slice(0, MAX_PDF_SLIDES);
	}
	if (slideIndexes) {
		const indexes = slideIndexes
			.filter((index) => Number.isInteger(index) && index >= 0 && index < count)
			.sort((a, b) => a - b);
		return selectPptxPdfSlides(slides, indexes, includeHiddenSlides).slice(0, MAX_PDF_SLIDES);
	}
	const from = Math.max(1, Math.floor(selection.from ?? 1));
	const to = Math.min(count, Math.floor(selection.to ?? count));
	if (!(from <= to)) return [];
	return selectPptxPdfSlides(slides, { from: from - 1, to: to - 1 }, includeHiddenSlides).slice(
		0,
		MAX_PDF_SLIDES,
	);
}
