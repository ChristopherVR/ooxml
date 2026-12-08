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
	/** Record differences in run and paragraph formatting; default true. */
	compareFormatting?: boolean;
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
	/** Moves other than unique, whole unchanged body paragraphs may remain insertions and deletions. */
	'moves',
	/** Paragraph formatting keeps the revised document's; no `w:pPrChange` is recorded. */
	'paragraphFormatting',
	/** Some table properties, including changed grids, remain untracked. */
	'tableFormatting',
	/** Some section boundaries or settings were not compared. */
	'sections',
] as const;
export type UncomparedDocumentPart = (typeof UNCOMPARED_DOCUMENT_PARTS)[number];

export interface CompareSummary {
	/** Spans of inserted text, paragraph marks and table rows. */
	insertions: number;
	/** Spans of deleted text, paragraph marks and table rows. */
	deletions: number;
	/** Run and paragraph formatting revisions. */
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
