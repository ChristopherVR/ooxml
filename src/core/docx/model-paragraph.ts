import type { StyleMetadata } from './style-metadata';
// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type {
	StHAnchor,
	StHeightRule,
	StJc,
	StTabJc,
	StTabTlc,
	StVAnchor,
	StWrap,
	StXAlign,
	StYAlign,
} from './generated/wml-simple-types';
import type { ContentControl } from './content-control-model';
import type { Revision, TextRun } from './model-run';
import type { SignedTwips, Twips } from './units';

/** Text frame properties (`w:framePr`) for a non-drop-cap framed paragraph. */
export interface ParagraphFrame {
	widthTwips?: Twips;
	heightTwips?: Twips;
	heightRule?: StHeightRule;
	xTwips?: SignedTwips;
	yTwips?: SignedTwips;
	xAlign?: StXAlign;
	yAlign?: StYAlign;
	hAnchor?: StHAnchor;
	vAnchor?: StVAnchor;
	hSpaceTwips?: Twips;
	vSpaceTwips?: Twips;
	wrap?: StWrap;
}

/** A paragraph tab stop (`w:tab`): position from the text margin, alignment and leader fill. */
export interface TabStop {
	posTwips: SignedTwips;
	align: StTabJc;
	leader?: StTabTlc;
}
export interface Paragraph {
	type: 'paragraph';
	/** Stable identity across edits, unique throughout the document. */
	id: string;
	runs: TextRun[];
	/** Complete XML basis restored by paragraph-format rejection; known edits overlay it. */
	restoredParagraphPropertiesXml?: string;
	/** Complete source `w:pPr` basis for property snapshots and preservation after editor conversion. */
	sourceParagraphPropertiesXml?: string;
	align?: 'left' | 'center' | 'right' | 'justify';
	/**
	 * The exact `w:jc` value read from the file (`start`, `end`, `distribute`, kashida variants...).
	 * `align` is derived from it for rendering; it is only authoritative while `align` still equals
	 * `alignFromJustification(justification, rtl)`, since editors change `align` alone.
	 */
	justification?: StJc;
	/** Paragraph base direction from direct `w:bidi`; undefined inherits. */
	direction?: 'ltr' | 'rtl';
	style?: string;
	/** Word paragraph spacing and indentation values, kept in their native twip units (1/20 pt). */
	spacingBeforeTwips?: Twips;
	spacingAfterTwips?: Twips;
	/** `w:beforeAutospacing` / `w:afterAutospacing`: HTML auto spacing (14 pt) replaces the twips. */
	spacingBeforeAuto?: boolean;
	spacingAfterAuto?: boolean;
	lineSpacingTwips?: SignedTwips;
	/** `auto` uses 240ths of a line; `exact` and `atLeast` use twips. */
	lineSpacingRule?: 'auto' | 'exact' | 'atLeast';
	indentLeftTwips?: SignedTwips;
	indentRightTwips?: SignedTwips;
	indentStartTwips?: SignedTwips;
	indentEndTwips?: SignedTwips;
	firstLineTwips?: Twips;
	hangingTwips?: Twips;
	/** Direct `w:numPr` on this paragraph; undefined may still inherit numbering through `style`. */
	numbering?: { numId: number; level: number };
	/**
	 * `w:pPr/w15:collapsed`: the heading is saved collapsed. Read, and set to `false` by Inspect
	 * Document's Collapsed Headings, which makes the writer remove the element (it never adds one;
	 * an absent value leaves the saved mark alone).
	 */
	collapsed?: boolean;
	/** `w:pPr/w:pageBreakBefore`: start a new page; false cancels an inherited style. */
	pageBreakBefore?: boolean;
	/** Tracked insertion/deletion of the paragraph mark itself (the paragraph break). */
	markRevision?: Revision;
	/**
	 * The insertion of a paragraph mark that was then deleted with tracking (`w:ins` and `w:del`
	 * together): `markRevision` is the deletion, this is the insertion kept for saving, and for
	 * rejecting the deletion.
	 */
	markInsertion?: Revision;
	/**
	 * A legacy tracked list-number change (`w:numPr/w:numberingChange` or `w:numPr/w:ins`), which
	 * Word 16 lists as "Formatted Bullets and Numbering"; accepting or rejecting it only removes it.
	 */
	numberingRevision?: Revision;
	/** Tracked paragraph formatting, including the prior `w:pPr` XML snapshot. */
	formatRevision?: Revision;
	/** Custom tab stops (`w:tabs`), in document order. */
	tabStops?: TabStop[];
	/** `w:keepNext`: keep this paragraph on the same page as the next. `false` cancels a style. */
	keepNext?: boolean;
	/** `w:keepLines`: never split this paragraph across pages. */
	keepLines?: boolean;
	/** `w:widowControl`: avoid single lines at a page's top or bottom (on unless turned off). */
	widowControl?: boolean;
	/** `w:contextualSpacing`: no spacing between paragraphs of the same style. */
	contextualSpacing?: boolean;
	/** `w:suppressLineNumbers`: omit this paragraph from line numbering; false overrides a style. */
	suppressLineNumbers?: boolean;
	/** `w:snapToGrid`: use the section's line grid unless this paragraph opts out. */
	snapToGrid?: boolean;
	/** `w:suppressAutoHyphens`: suppress automatic hyphenation on this paragraph; read-only. */
	suppressAutoHyphens?: boolean;
	/**
	 * `w:kinsoku`: East Asian line-start and line-end prohibition (on when absent). Read-only like
	 * `borders`: the source XML keeps it and it is not written for new paragraphs.
	 */
	kinsoku?: boolean;
	/** `w:wordWrap`: a Latin word moves whole to the next line (on when absent); read-only. */
	wordWrap?: boolean;
	/** `w:autoSpaceDE`: space between East Asian and Western letters (on when absent); read-only. */
	autoSpaceDE?: boolean;
	/** `w:autoSpaceDN`: space between East Asian letters and digits (on when absent); read-only. */
	autoSpaceDN?: boolean;
	/** `w:overflowPunct`: line-end punctuation may hang past the margin (on when absent); read-only. */
	overflowPunct?: boolean;
	/**
	 * `w:outlineLvl` as a 1-9 level, or 0 for body text (`w:val="9"`, which cancels a style's
	 * level). Read-only like `borders`: the source XML keeps it and it is not written for new paragraphs.
	 */
	outlineLevel?: number;
	/**
	 * `w:framePr/@w:dropCap`: this paragraph is a drop cap frame (the initial letter) for the
	 * paragraph that follows. `lines` is the number of text lines it spans.
	 */
	dropCap?: { style: 'drop' | 'margin'; lines: number; distanceTwips?: Twips };
	/** Floating paragraph properties. Drop caps use `dropCap` instead. */
	frame?: ParagraphFrame;
	/** `w:pBdr`; read-only (preserved in the source XML, not written for new paragraphs). */
	borders?: import('./table-model').ParagraphBorders;
	/** `w:shd/@w:fill` as `#rrggbb`, or `auto` to clear inherited shading. */
	shadingFill?: string;
	/** `w:shd/@w:themeFill` (+ tint/shade); it wins over the cached `shadingFill`. */
	shadingThemeFill?: import('./theme-model').ThemeColorReference;
	percentageShading?: import('./percentage-shading').PercentageShading;
	/**
	 * Bookmark names starting in this paragraph (`w:bookmarkStart/@w:name`). A name added here
	 * without an anchor in `bookmarkAnchors` is written around the whole paragraph; removed names
	 * lose their markers here.
	 */
	bookmarks?: string[];
	/**
	 * Where each bookmark edge in this paragraph sits, at character precision. When present and
	 * measured against the paragraph's current runs, the writer puts the bookmark markers exactly
	 * there and removes the ones no longer listed.
	 */
	bookmarkAnchors?: import('./text-anchors').ParagraphAnchors;
	/**
	 * Editable ranges (`w:permStart`/`w:permEnd`) covering text of this paragraph. Read only: the
	 * markers stay in the source and are carried through edits. Enforced under document protection.
	 */
	permissions?: import('./form-field-model').PermissionRange[];
	/** The block-level content control (`w:sdt` around paragraphs) this paragraph belongs to. */
	contentControl?: ContentControl;
	/**
	 * The block-level controls around `contentControl`, outermost first: a repeating section around
	 * its item, a group around the controls it holds. A new paragraph is written inside each.
	 */
	outerContentControls?: ContentControl[];
}
/** Direct paragraph properties supported by the editor, in native Word units. */
export type ParagraphFormatting = Pick<
	Paragraph,
	| 'align'
	| 'justification'
	| 'direction'
	| 'spacingBeforeTwips'
	| 'spacingAfterTwips'
	| 'spacingBeforeAuto'
	| 'spacingAfterAuto'
	| 'lineSpacingTwips'
	| 'lineSpacingRule'
	| 'indentLeftTwips'
	| 'indentRightTwips'
	| 'indentStartTwips'
	| 'indentEndTwips'
	| 'firstLineTwips'
	| 'hangingTwips'
	| 'pageBreakBefore'
	| 'keepNext'
	| 'keepLines'
	| 'widowControl'
	| 'contextualSpacing'
	| 'suppressLineNumbers'
	| 'snapToGrid'
	| 'suppressAutoHyphens'
	| 'kinsoku'
	| 'wordWrap'
	| 'autoSpaceDE'
	| 'autoSpaceDN'
	| 'overflowPunct'
	| 'snapToGrid'
	| 'outlineLevel'
	| 'frame'
	| 'borders'
	| 'shadingFill'
	| 'shadingThemeFill'
	| 'percentageShading'
	| 'tabStops'
>;
export interface ParagraphStyleDefinition extends StyleMetadata {
	next?: string;
	linkedStyle?: string;
	formatting: ParagraphFormatting;
	/** Numbering inherited by paragraphs using this style through `w:pPr/w:numPr` in `styles.xml`. */
	numbering?: { numId: number; level: number };
}
/**
 * Parsed source style data. It is retained for inheritance and never flattened on save. A catalog
 * is a value: what a style inherits is resolved once per `styles` record, so an edit replaces the
 * record (and the styles it changes) rather than changing a style in place.
 */
export interface ParagraphStyleCatalog {
	docDefaults: ParagraphFormatting;
	styles: Record<string, ParagraphStyleDefinition>;
	warnings: string[];
}
