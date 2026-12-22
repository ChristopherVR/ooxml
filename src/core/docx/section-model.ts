// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Sections, headers/footers and footnotes/endnotes.
import type { Block } from './model';
import type {
	StDocGrid,
	StNumberFormat,
	StSectionMark,
	StVerticalJc,
} from './generated/wml-simple-types';
import type { TableBorderSide } from './table-model';
import type { SignedTwips, Twips } from './units';

/** A page border line; `spacePoints` is its `w:space` distance from the measured edge. */
export type PageBorderSide = TableBorderSide;
/** `w:pgBorders`: sides plus where they are measured from and on which pages they show. */
export interface PageBorders {
	top?: PageBorderSide;
	left?: PageBorderSide;
	bottom?: PageBorderSide;
	right?: PageBorderSide;
	/** `w:offsetFrom`: `page` (default) measures from the page edge, `text` from the margins. */
	offsetFrom?: 'page' | 'text';
	display?: 'allPages' | 'firstPage' | 'notFirstPage';
	zOrder?: 'front' | 'back';
}

/** The section's `w:docGrid`, with character pitch stored as a signed 1/4096 pt adjustment. */
export interface SectionDocumentGrid {
	type?: StDocGrid;
	linePitchTwips?: Twips;
	charSpace?: number;
}
/** Header/footer content, parsed with the same paragraph/table parser as the body. */
export interface HeaderFooterContent {
	blocks: Block[];
	/** The header or footer package part, e.g. `word/header1.xml`; several sections may share one. */
	partName?: string;
	/** Source package part to preserve XML and relationships when making an independent copy. */
	sourcePartName?: string;
}
/** One `w:headerReference`/`w:footerReference` slot resolved into content, if present. */
export interface HeaderFooterSlots {
	default?: HeaderFooterContent;
	even?: HeaderFooterContent;
	first?: HeaderFooterContent;
}
export interface SectionColumn {
	widthTwips: Twips;
	spacingTwips?: Twips;
}
/** `w:cols`: newspaper-style column layout for the section. */
export interface SectionColumns {
	count: number;
	spacingTwips?: Twips;
	equalWidth: boolean;
	separator?: boolean;
	/** Present only when `equalWidth` is false and individual `w:col` widths were given. */
	widths?: SectionColumn[];
}
export interface SectionPageNumbering {
	start?: number;
	/** Raw `w:pgNumType/@w:fmt` token, e.g. `decimal`, `upperRoman`. */
	format?: StNumberFormat;
}
/**
 * One `w:sectPr` (paragraph-level section break or the final body section), in native Word
 * units. The pagination engine is the primary consumer; this package does not lay out pages.
 */
export interface LineNumberSettings {
	/** Show a number on every n-th line (`w:countBy`, at least 1). */
	countBy: number;
	/** First visible number of a restart (one more than the zero-based `w:start`, default 1). */
	start: number;
	/** `w:restart`: start over each page, each section, or never. */
	restart: 'newPage' | 'newSection' | 'continuous';
	/** Gap between the number and the text (`w:distance`); undefined lets the renderer choose. */
	distanceTwips?: number;
}
export interface SectionProperties {
	/** Id of the last block (paragraph or table) this section covers. */
	endsAtBlockId: string;
	type: StSectionMark;
	pageWidthTwips: Twips;
	pageHeightTwips: Twips;
	orientation: 'portrait' | 'landscape';
	marginTopTwips: SignedTwips;
	marginRightTwips: Twips;
	marginBottomTwips: SignedTwips;
	marginLeftTwips: Twips;
	headerDistanceTwips?: Twips;
	footerDistanceTwips?: Twips;
	gutterTwips?: Twips;
	/** Place a side gutter on the right (`w:rtlGutter`). */
	rtlGutter?: boolean;
	/** Printer-specific tray numbers from w:paperSrc. */
	paperSource?: { first?: number; other?: number };
	columns: SectionColumns;
	/** A `w:docGrid` that controls line pitch in this section. */
	documentLineGrid?: {
		type: Exclude<StDocGrid, 'default'>;
		pitchTwips: Twips;
		characterPitchDelta?: number;
	};
	/** w15:footnoteColumns; zero or absent matches the section columns. */
	footnoteColumns?: number;
	/** `w:endnotePr/w:numFmt` of the section: the format of the endnotes referenced in it. */
	endnoteNumFmt?: StNumberFormat;
	/** `w:noEndnote`: the section's endnotes go to the end of the next section that shows them. */
	noEndnote?: true;
	/** `w:titlePg`: the section's first page uses distinct first-page headers/footers. */
	titlePage?: boolean;
	/**
	 * `w:formProt w:val="0"`: the section stays editable while the document is protected for
	 * filling in forms (Word protects every other section). Read only.
	 */
	formProtection?: false;
	/** `w:bidi`: a right-to-left section; Word prints its line numbers in the right margin. Read only. */
	rightToLeft?: true;
	verticalAlign?: StVerticalJc;
	pageNumbering?: SectionPageNumbering;
	/** `w:lnNumType` is present (line numbers are on for this section). */
	lineNumbering?: boolean;
	/** The `w:lnNumType` values behind `lineNumbering`. */
	lineNumberSettings?: LineNumberSettings;
	/** `w:pgBorders`: the section's page border lines. */
	pageBorders?: PageBorders;
	documentGrid?: SectionDocumentGrid;
	headers?: HeaderFooterSlots;
	footers?: HeaderFooterSlots;
	/** `w:sectPr/w:sectPrChange`: a tracked section-property change. */
	formatRevision?: import('./model-run').Revision;
}
/** One footnote or endnote body, parsed with the same paragraph/table parser as the body. */
export interface Note {
	id: string;
	blocks: Block[];
	/**
	 * The note of the loaded file this one was (Convert Notes), when it holds drawings only that
	 * file has; `as` is the id it was given when it moved, which its paragraph ids start with.
	 */
	movedFrom?: { kind: 'footnote' | 'endnote'; id: string; as: string };
}
