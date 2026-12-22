import type { DocumentModel } from '../model';

/** How finely changed text is marked, as in Word's Compare Documents "Show changes at". */
export type CompareGranularity = 'word' | 'character';

export interface CompareDocumentsOptions {
	/** The author of every revision the comparison records (Word's "Label changes with"). */
	author: string;
	/** The revision date; an ISO 8601 string or a `Date`. Default: now. */
	date?: string | Date;
	/** Default `word`. */
	granularity?: CompareGranularity;
	/**
	 * Record differences in run, paragraph, table and section formatting (`w:rPrChange`,
	 * `w:pPrChange`, `w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`, `w:sectPrChange`); default
	 * true, as Word's `CompareFormatting`.
	 */
	compareFormatting?: boolean;
	/** Compare headers and footers section by section; default true, as Word's `CompareHeaders`. */
	compareHeaders?: boolean;
	/**
	 * Compare the text of paired footnotes and endnotes; default true, as Word's `CompareFootnotes`.
	 * When off, paired notes keep the revised text; added and deleted references stay tracked.
	 */
	compareFootnotes?: boolean;
	/** Compare the text inside matched text boxes; default true, as Word's `CompareTextboxes`. */
	compareTextBoxes?: boolean;
	/**
	 * Keep the original's comments (on unchanged text and on deleted text); default true, as Word's
	 * `CompareComments`. When off, the result holds the revised document's comments only.
	 */
	compareComments?: boolean;
	/** Record moved paragraphs as `w:moveFrom`/`w:moveTo`; default true, as Word's `CompareMoves`. */
	compareMoves?: boolean;
	/**
	 * With `compareMoves`, also record text moved between the middles of two paragraphs (or from
	 * the end of one to the end of another) as a move. Word 16 leaves such text as a deletion and
	 * an insertion, so the default (false) does too.
	 */
	allTextMoves?: boolean;
}

/** `author` labels what differs between the copies without tracking. */
export interface CombineDocumentsOptions extends CompareDocumentsOptions {
	/**
	 * Whose formatting stays where both copies changed the same text's formatting: a document can
	 * hold one formatting change per text. Default `original`.
	 */
	keepFormattingFrom?: 'original' | 'revised';
}

/** Document parts a comparison may report as omitted or incomplete. */
export const UNCOMPARED_DOCUMENT_PARTS = [
	/** Some header/footer slots were not compared. */
	'headersAndFooters',
	/** Some footnote or endnote references have no note content to compare. */
	'notes',
	/** Comment edits are not revisions; original comments are kept where their anchored text is deleted. */
	'comments',
	/** Text boxes or shapes without a matching supported story remain whole objects. */
	'textBoxes',
	/** Moves turned off, or moved text that is not a unique, whole body paragraph left as delete and insert. */
	'moves',
	/** Formatting turned off, or prior paragraph formatting that names a style, list or relationship that cannot be restored. */
	'paragraphFormatting',
	/** Some table properties, including changed grids, remain untracked. */
	'tableFormatting',
	/** Some section boundaries or settings were not compared. */
	'sections',
] as const;
export type UncomparedDocumentPart = (typeof UNCOMPARED_DOCUMENT_PARTS)[number];

export interface CompareSummary {
	/** Spans of inserted text, paragraph marks, table rows and cells. */
	insertions: number;
	/** Spans of deleted text, paragraph marks, table rows and cells. */
	deletions: number;
	/** Run, paragraph, table and section formatting revisions. */
	formatChanges: number;
}

export interface CompareDocumentsResult {
	/** The new package: the revised document with the differences as tracked changes. */
	bytes: Uint8Array;
	/** `bytes` loaded again, so the model and the package agree. */
	model: DocumentModel;
	summary: CompareSummary;
	/** Content the comparison could not carry over or represent, in plain words. */
	warnings: string[];
	/** Parts that were not compared in full for this result. */
	notCompared: readonly UncomparedDocumentPart[];
}

export interface CombineDocumentsResult extends CompareDocumentsResult {
	/** Every reviewer with tracked changes in the result, and how many each has. */
	reviewers: { author: string; changes: number }[];
	/**
	 * Places both copies changed: `text` where each inserted its own text (both are shown, the
	 * original's first) or a move came apart, `formatting` where one copy's formatting had to give way.
	 */
	conflicts: { text: number; formatting: number };
}
