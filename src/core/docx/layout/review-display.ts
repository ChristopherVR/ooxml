import type { DocumentModel, Paragraph, TextRun } from '../model';
import { mapDocumentParagraphs } from '../document-paragraphs';
import { isRunHiddenForReview, type ReviewDisplayMode } from '../review-formatting-display';
import type { LayoutHyphenation, OversizedCantSplitRow } from './input';
import type { LayoutFontSpec, TextMeasurer } from './measure';

export interface LayoutReviewOptions {
	reviewDisplayMode?: ReviewDisplayMode;
	/** Set when the caller already projected `model` through `reviewDocumentFormatting`. */
	reviewProjected?: boolean;
	/** Keep paragraph and manual line break marks for PDF text extraction. */
	includeLineEndMarks?: true;
	chartMeasurer?: TextMeasurer;
	/** An English dictionary prepared for the document's automatic hyphenation. */
	englishHyphenation?: NonNullable<LayoutHyphenation['englishDictionary']>;
	/** Localized built-in short date for linked chart axes. */
	shortDateFormat?: string;
	/** Time of pagination, shared by the document's date and time fields. */
	now?: Date;
	/** The machine's DATE and TIME pictures for fields without `\@` (`ClockFieldDefaults`). */
	clockDefaults?: import('../field-date').ClockFieldDefaults;
	/** Resolve unlocked page cross-references after pagination for Print Layout and PDF export. */
	refreshPageReferences?: boolean;
	/**
	 * Word's display language for the words of `PAGEREF \p` (`relativePageReferenceText`); Word
	 * shows them in its own language, not the field's. English by default.
	 */
	pageReferenceLanguage?: string;
	/** A host's supplied fallback face for a grapheme that the requested font lacks. */
	fontForGrapheme?: (grapheme: string, font: LayoutFontSpec) => string | undefined;
	/** Whether the host has a symbol-encoded font face for `family` (e.g. Wingdings, Symbol) (#586). */
	hasSymbolFont?: (family: string) => boolean;
	/** How to paginate a `w:cantSplit` row taller than an empty page/column (`'split'` by default). */
	oversizedCantSplitRow?: OversizedCantSplitRow;
	/** Called with the pages there will be before each new one; it stops the layout by throwing. */
	beforePage?: (pages: number) => void;
	/** Fields that draw their codes instead of their results (Toggle Field Codes). */
	fieldCodes?: import('./field-code-runs').FieldCodeDisplay;
}

/** Inline atoms occupy one source position even when their display text is empty. */
export function reviewSourceLength(run: TextRun): number {
	return run.equation ||
		run.ruby ||
		run.break ||
		run.fieldChar ||
		run.fieldCode !== undefined ||
		run.noteReference ||
		run.image
		? 1
		: run.text.length;
}

/** Visible references and objects for derived numbering, notes and float placement only. */
export function visibleReviewParagraph(paragraph: Paragraph, mode: ReviewDisplayMode): Paragraph {
	return mode === 'all'
		? paragraph
		: {
				...paragraph,
				runs: paragraph.runs.filter((run) => !isRunHiddenForReview(run, mode)),
			};
}

export function visibleReviewModel(model: DocumentModel, mode: ReviewDisplayMode): DocumentModel {
	return mode === 'all'
		? model
		: mapDocumentParagraphs(model, (paragraph) => visibleReviewParagraph(paragraph, mode));
}
