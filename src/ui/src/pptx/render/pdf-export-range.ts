/**
 * The Range step of File > Export > PDF, like PowerPoint's Save as PDF options: All slides,
 * the Current slide, or Slides from-to, plus "Include hidden slides". Pure: the dialog
 * (`pptx-ui-pdf-export-dialog`) edits a {@link PdfExportChoice}; the binding turns the confirmed
 * choice into the slide selection the vector export reads.
 */
import {
	MAX_PDF_SLIDES,
	selectPdfSlides,
	type PdfSlideSelection,
} from '../export/pdf-vector-select';

export type PdfExportRange = 'all' | 'current' | 'slides' | 'selection' | 'customShow';

export interface PdfExportCustomShow {
	id: string;
	name: string;
	slideIndexes: readonly number[];
}

export interface PdfExportSources {
	selected: readonly number[];
}

/** What the PDF options dialog asks. Slide numbers are 1-based. */
export interface PdfExportChoice {
	range: PdfExportRange;
	customShowId?: string;
	from: number;
	to: number;
	includeHiddenSlides: boolean;
	indexes?: readonly number[];
	publication?: PdfSlideSelection['publication'];
	optimizeFor?: PdfSlideSelection['optimizeFor'];
}

/** Why a choice cannot be exported (a dictionary key suffix under `pptx.pdfExport.dialog.`). */
export type PdfExportChoiceError = 'rangeInvalid' | 'rangeEmpty' | 'tooMany' | 'customShowEmpty';

/** The choice the dialog opens with: every slide, hidden ones as Options > Advanced says. */
export function initialPdfExportChoice(
	slideCount: number,
	includeHiddenSlides: boolean,
): PdfExportChoice {
	return { range: 'all', from: 1, to: Math.max(1, slideCount), includeHiddenSlides };
}

/**
 * The selection a confirmed choice exports. The current slide is exported even when it is
 * hidden: choosing it is explicit.
 */
export function resolvePdfExportSelection(
	choice: PdfExportChoice,
	currentIndex: number,
	customShows: readonly PdfExportCustomShow[] = [],
): PdfSlideSelection {
	const selection = selectionOf(choice, currentIndex, customShows);
	return choice.optimizeFor ? { ...selection, optimizeFor: choice.optimizeFor } : selection;
}

function selectionOf(
	choice: PdfExportChoice,
	currentIndex: number,
	customShows: readonly PdfExportCustomShow[],
): PdfSlideSelection {
	const publication = choice.publication ? { publication: choice.publication } : {};
	switch (choice.range) {
		case 'selection':
			return {
				slideIndexes: choice.indexes ?? [],
				includeHiddenSlides: choice.includeHiddenSlides,
				...publication,
			};
		case 'current':
			return {
				...publication,
				slideIndexes: [Math.max(0, Math.floor(currentIndex))],
				includeHiddenSlides: true,
			};
		case 'customShow':
			return {
				...publication,
				orderedSlideIndexes:
					customShows.find((show) => show.id === choice.customShowId)?.slideIndexes ?? [],
				includeHiddenSlides: false,
			};
		case 'slides':
			return {
				...publication,
				from: choice.from,
				to: choice.to,
				includeHiddenSlides: choice.includeHiddenSlides,
			};
		default:
			return { ...publication, includeHiddenSlides: choice.includeHiddenSlides };
	}
}

/** Whether `choice` can be exported from `slides`; the error explains why not. */
export function validatePdfExportChoice(
	choice: PdfExportChoice,
	slides: readonly { hidden?: boolean }[],
	currentIndex: number,
	customShows: readonly PdfExportCustomShow[] = [],
): PdfExportChoiceError | undefined {
	if (choice.range === 'slides') {
		const { from, to } = choice;
		if (
			!Number.isInteger(from) ||
			!Number.isInteger(to) ||
			from < 1 ||
			to < from ||
			to > slides.length
		)
			return 'rangeInvalid';
	}
	const selection = resolvePdfExportSelection(choice, currentIndex, customShows);
	const indexes = selection.orderedSlideIndexes ?? selection.slideIndexes;
	if (indexes?.some((n) => !Number.isInteger(n) || n < 0 || n >= slides.length))
		return 'rangeInvalid';
	const count = indexes
		? indexes.filter((i) => selection.includeHiddenSlides || !slides[i]?.hidden).length
		: slides
				.slice((selection.from ?? 1) - 1, selection.to)
				.filter((slide) => selection.includeHiddenSlides || !slide.hidden).length;
	if (count > MAX_PDF_SLIDES) return 'tooMany';
	if (selectPdfSlides(slides, selection).length) return undefined;
	return choice.range === 'customShow' ? 'customShowEmpty' : 'rangeEmpty';
}

/** Parse a slide-number field: a whole number, or `NaN`. */
export function parsePdfSlideNumber(value: string): number {
	const text = value.trim();
	return /^\d+$/u.test(text) ? Number(text) : Number.NaN;
}

/** Both output modes can publish the selected slides through the shared capture stage. */
export function pdfExportAsksForRange(settings: { mode: 'vector' | 'pictures' }): boolean {
	return settings.mode === 'vector' || settings.mode === 'pictures';
}
