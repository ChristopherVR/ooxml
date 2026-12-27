// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type {
	StHighlightColor,
	StPTabAlignment,
	StPTabLeader,
	StPTabRelativeTo,
} from './generated/wml-simple-types';
import type { ContentControl } from './content-control-model';
import type { FormField } from './form-field-model';
import type { HyperlinkInfo, InlineImage } from './inline-model';
import type { NumberTypography } from './number-typography';
import type {
	ThemeColorReference,
	ThemeFontReference,
	ThemeFontScript,
	WordUnderlineStyle,
} from './theme-model';
import type { HalfPoints, SignedTwips } from './units';

/** A tracked-change revision recorded on a run or paragraph mark. */
export interface Revision {
	/** Prior `w:rPr` snapshot for an imported run-formatting change. */
	previousRunPropertiesXml?: string;
	/** Prior `w:pPr` snapshot for an imported paragraph-formatting change. */
	previousParagraphPropertiesXml?: string;
	/** Prior `w:tblPr`, `w:trPr`, `w:tcPr`, `w:tblGrid` or `w:sectPr` snapshot for a property change. */
	previousPropertiesXml?: string;
	/**
	 * Prior model fields of a table, row, cell, grid or section property change recorded in the
	 * editor; the writer turns them into the saved snapshot (`property-revisions.ts`).
	 */
	previousProperties?: Record<string, unknown>;
	kind:
		| 'insert'
		| 'delete'
		| 'moveFrom'
		| 'moveTo'
		| 'formatChange'
		| 'paragraphChange'
		| 'tableChange'
		| 'rowChange'
		| 'cellChange'
		| 'sectionChange'
		// Tracked cell insertions, deletions and merges (`table-cell-revisions.ts`).
		| 'cellInsert'
		| 'cellDelete'
		| 'cellMerge'
		// A legacy list-number change (`w:numPr/w:numberingChange` or `w:numPr/w:ins`).
		| 'numberingChange';
	/** `w:numberingChange/@w:original`: the earlier list number's text; absent for `w:numPr/w:ins`. */
	numberingOriginal?: string;
	/**
	 * For `moveFrom`/`moveTo`: the move this text belongs to. Both sides share `name` (from
	 * `w:moveFromRangeStart`/`w:moveToRangeStart`); `rangeId` is that range marker's `w:id`.
	 */
	move?: { name: string; rangeId?: string };
	author: string;
	date?: string;
	/** Modern Word's UTC revision timestamp (`w16du:dateUtc`). */
	dateUtc?: string;
	/** Source `w:id`; not guaranteed unique outside the paragraph it was parsed from. */
	id: string;
}

export interface TextRun extends NumberTypography {
	text: string;
	/** The saved editing session of this run (`w:rsidR` or the paragraph's `w:rsidRDefault`). */
	revisionSessionId?: string;
	/** The saved editing session that last changed the run's formatting (`w:rsidRPr`). */
	formattingSessionId?: string;
	/** Literal U+00AD in text: true for every occurrence, otherwise zero-based U+00AD ordinals. */
	literalSoftHyphens?: true | readonly number[];
	/** Run-format history inside an insertion, deletion or move wrapper. */
	formatRevision?: Revision;
	/** Complete source properties retained when current formatting contains unsupported OOXML. */
	sourceRunPropertiesXml?: string;
	/** Complete XML basis restored by rejecting a run-format revision; known property edits overlay it. */
	restoredRunPropertiesXml?: string;
	/** Imported, display-only equation. Source OMML is preserved; equation editing is unsupported. */
	equation?: { omml: string; display: boolean };
	/** Both tiers of a phonetic guide occupy a single inline position. */
	ruby?: import('./ruby').RubyGuide;
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	/** Word named highlight color, such as `yellow` or `lightGray`. */
	highlight?: StHighlightColor;
	verticalAlign?: 'baseline' | 'superscript' | 'subscript';
	/** Direct Word run language tag (`w:lang/@w:val`), without automatic detection. */
	language?: string;
	/** Direct East Asian script language tag (`w:lang/@w:eastAsia`). */
	eastAsiaLanguage?: string;
	/** Direct complex-script language tag (`w:lang/@w:bidi`). */
	bidiLanguage?: string;
	/** Explicit run-level bidirectional override; `false` means direct off, undefined inherits. */
	rtl?: boolean;
	/** Font size in points (whole or half points, e.g. 10.5); `HalfPoints` is the on-disk `w:sz`. */
	fontSize?: number;
	fontFamily?: string;
	/** The `w:rFonts/@w:hAnsi` font when it differs from the ASCII one (`fontFamily`). */
	fontFamilyHAnsi?: string;
	/**
	 * The run named an ASCII font and no hAnsi font (`w:rFonts` with `w:ascii` only), so its hAnsi
	 * font, literal or theme, is still the one the styles and document defaults give (not the ASCII
	 * font, as when ascii and hAnsi agree).
	 */
	fontHAnsiInherited?: true;
	/** Resolved formatting only: the hAnsi theme font a run with `fontHAnsiInherited` inherits. */
	fontHAnsiTheme?: ThemeFontReference;
	/** Direct East Asian font (`w:rFonts/@w:eastAsia`). */
	fontFamilyEastAsia?: string;
	/**
	 * `w:rFonts/@w:hint="eastAsia"`: characters both East Asian and Western fonts carry (general
	 * punctuation, symbols) take the East Asian font.
	 */
	fontHint?: 'eastAsia';
	/** Direct complex-script font (`w:rFonts/@w:cs`). */
	fontFamilyComplexScript?: string;
	/** Complex-script font size in points (`w:szCs`). */
	fontSizeComplexScript?: number;
	/** Use complex-script formatting for every character of this run. */
	forceComplexScript?: boolean;
	boldComplexScript?: boolean;
	italicComplexScript?: boolean;
	/** Direct RGB color or `auto`. May coexist with `colorTheme` as Word's stored fallback. */
	color?: string;
	/**
	 * A run that is itself a page or column break marker (`w:br` type page/column) instead of
	 * visible text. `text` is empty on these runs; editors render a distinct visible marker.
	 */
	break?: 'page' | 'column';
	/**
	 * `w:br/@w:clear` of the run's break: where the text restarts past floating objects (`left`,
	 * `right` or `all`). On a line break the run's text is the single `\n` of that break.
	 */
	breakClear?: 'left' | 'right' | 'all';
	/**
	 * A run that is itself a footnote/endnote reference mark (`w:footnoteReference` /
	 * `w:endnoteReference`) instead of visible text. `text` is empty on these runs; the numeric
	 * mark is derived from document order, not stored here.
	 */
	noteReference?: {
		kind: 'footnote' | 'endnote';
		id: string;
		/** The author’s literal mark carried by a reference with `w:customMarkFollows`. */
		customMark?: string;
	};
	/** The automatic number mark (`w:footnoteRef`/`w:endnoteRef`) that starts a note's own text. */
	noteMark?: 'footnote' | 'endnote';
	/** Automatic horizontal rule in a note separator story. */
	noteSeparator?: 'separator' | 'continuationSeparator';
	/**
	 * Present on runs holding a field's displayed result (`w:fldSimple`, or text between a complex
	 * field's `separate` and `end`). Cached display metadata; saving recalculates only the STYLEREF
	 * results of headers and footers (`refreshStyleRefFields`).
	 */
	field?: { instr: string; simple?: boolean };
	/**
	 * Imported field identity, not an OOXML attribute and never written. A simple field's result
	 * runs share `<paragraph id>:simple-field-<n>`; every run of a complex field (markers,
	 * instruction, result) shares `<paragraph id>:field-<n>`, numbered in the paragraph of its
	 * `begin`, except a run with only properties. A run of a nested field carries the innermost
	 * field's.
	 */
	fieldInstanceId?: string;
	/** Structural flags on a simple wrapper or a complex marker, not cached-result formatting. */
	fieldFlags?: { locked?: boolean; dirty?: boolean };
	/** A complex field's `w:fldChar` marker run (begin, separate or end); `text` is empty. */
	fieldChar?: 'begin' | 'separate' | 'end';
	/**
	 * A complex field's instruction text run, e.g. ` TOC \o "1-3" `. Embedded carriage returns
	 * and line breaks are represented by CR and LF respectively. `text` is empty.
	 */
	fieldCode?: string;
	/** On a legacy form field's begin marker: the field's `w:ffData`. */
	formField?: FormField;
	/**
	 * The symbol (`w:sym`) this run shows: its font and hexadecimal character code, such as
	 * Wingdings `F0FE`. Each occurrence of the symbol's private-use character in `text` is that
	 * symbol; the writer writes those characters back as `w:sym`.
	 */
	symbol?: { font: string; char: string };
	/**
	 * Per-offset symbol metadata when a single `<w:r>` holds multiple distinct `w:sym` elements
	 * (or a `w:sym` whose character also appears in `w:t`), so layout can draw each in its own font (#607).
	 */
	symbols?: readonly { offset: number; length: number; font: string; char: string }[];
	/**
	 * Every tab in this run is a positional tab (`w:ptab`), placed relative to the margin or indent
	 * rather than to the paragraph's tab stops; `text` holds a tab character for each.
	 */
	positionalTab?: {
		alignment: StPTabAlignment;
		relativeTo: StPTabRelativeTo;
		leader?: StPTabLeader;
	};
	/** Tracked-change metadata for this run; absent means the run has no pending revision. */
	revision?: Revision;
	/**
	 * The insertion of a run that was then deleted with tracking (`w:ins` and `w:del` around it, in
	 * either order): `revision` is the deletion, this is the insertion, kept for saving and for
	 * rejecting the deletion.
	 */
	insertion?: Revision;
	/** IDs of comments whose range covers this run. */
	commentIds?: string[];
	/** Direct `w:color/@w:themeColor` (+ themeTint/themeShade); drawn in the document theme, wins over `color`. */
	colorTheme?: ThemeColorReference;
	/** Character style reference (`w:rStyle/@w:val`); preserved and editable, not flattened. */
	style?: string;
	caps?: boolean;
	smallCaps?: boolean;
	/** `w:dstrike`; kept distinct from the single-line `strike` toggle. */
	doubleStrike?: boolean;
	/** `w:outline`, `w:shadow`, `w:emboss` and `w:imprint` (engrave): toggle text effects. */
	outline?: boolean;
	shadow?: boolean;
	emboss?: boolean;
	imprint?: boolean;
	/** Hidden text (`w:vanish`); the editor renders it dimmed rather than removing it. */
	vanish?: boolean;
	/** Excludes the run from spelling and grammar checking (`w:noProof`). */
	noProof?: boolean;
	/** Non-single underline style, e.g. `double`/`wave`; `underline` stays the simple on/off toggle. */
	underlineStyle?: WordUnderlineStyle;
	underlineColor?: string;
	/** `w:u/@w:themeColor` (+ themeTint/themeShade); wins over the cached `underlineColor`. */
	underlineColorTheme?: ThemeColorReference;
	/** `w:spacing/@w:val` character spacing, in twips (positive expands, negative condenses). */
	characterSpacingTwips?: SignedTwips;
	/** `w:snapToGrid`: characters follow the section's pitch when enabled. */
	snapToGrid?: boolean;
	/** `w:w` horizontal text scaling, in whole percent; 100 explicitly cancels inherited scaling. */
	textScalePercent?: number;
	/** The total width shared by adjacent runs with the same w:fitText id. */
	fitText?: { widthTwips: import('./units').Twips; id?: number };
	/** East Asian emphasis marks (w:em). An explicit none cancels the inherited mark. */
	emphasis?: import('./generated/wml-simple-types').StEm;
	eastAsianLayout?: import('./east-asian-layout').EastAsianLayout;
	/** Office 2010 OpenType ligature selection; undefined inherits. */
	ligatures?: import('./ligatures').Ligatures;
	/**
	 * Office 2010 `w14:shadow` text effect: blur radius and distance in EMU, direction in 60000ths of
	 * a degree. Read for the line height; the source XML keeps the effect on save.
	 */
	textShadow?: {
		blurRad: number;
		dist: number;
		dir: number;
		/** Turned off: what a style has is not drawn. */
		none?: true;
		color?: import('./text-effects').TextEffectColor;
	};
	/** Office 2010 `w14:glow` text effect: radius in EMU and its colour. */
	textGlow?: { rad: number; color?: import('./text-effects').TextEffectColor };
	/**
	 * Office 2010 `w14:reflection`: blur and distance in EMU, the visible end and the vertical scale in
	 * 1000ths of a percent. Read for the line height; the source XML keeps the effect on save.
	 */
	textReflection?: {
		blurRad: number;
		dist: number;
		endPos: number;
		sy: number;
		none?: true;
	};
	/**
	 * `w14:textOutline`: the line width in EMU and its colour, or `none`. `custom` marks a line the
	 * model cannot hold (a gradient): the XML keeps it, and replacing it writes the new value.
	 */
	textOutline?: {
		widthEmu: number;
		color?: import('./text-effects').TextEffectColor;
		none?: true;
		custom?: true;
	};
	/**
	 * `w14:textFill`: a solid colour or no fill; `custom` marks a gradient, which the XML keeps unless
	 * another `gradient` is set. A gradient the model cannot hold has none.
	 */
	textFill?: {
		color?: import('./text-effects').TextEffectColor;
		none?: true;
		custom?: true;
		gradient?: import('../drawingml/word-art-gradient').WordArtGradient;
	};
	/** `w14:stylisticSets`: OpenType `ss01` to `ss20`, at most 20, each on or off. */
	stylisticSets?: readonly { id: number; on: boolean }[];
	/** `w14:cntxtAlts`: OpenType contextual alternates. */
	contextualAlternates?: boolean;
	/** Word 2010 camera and lighting for text. The original effect XML is retained on save. */
	textScene3d?: {
		scene: import('../drawingml/text-3d-model').DrawingScene3D;
		shape?: import('../drawingml/text-3d-model').DrawingText3DValues;
	};
	/** `w:kern` minimum font size for kerning, in half-points; zero explicitly disables it. */
	kerningHalfPoints?: HalfPoints;
	/** `w:position` baseline displacement, in signed half-points; positive raises, negative lowers. */
	positionHalfPoints?: HalfPoints;
	/** Direct `w:shd/@w:fill` run shading. */
	shadingFill?: string;
	/** Border drawn around this run's text. */
	textBorder?: import('./table-model').TableBorderSide;
	/** Direct `w:shd` theme fill; kept alongside `shadingFill` without flattening. */
	shadingThemeFill?: ThemeColorReference;
	/** Direct `w:rFonts` theme font references, per script; resolved via the document theme. */
	fontTheme?: Partial<Record<ThemeFontScript, ThemeFontReference>>;
	/** Present when this run is an inline picture instead of text; `text` is empty. */
	image?: InlineImage;
	/** The inline content control (`w:sdt`) this run sits in; every run of one control shares its `id`. */
	contentControl?: ContentControl;
	/**
	 * The inline controls around `contentControl`, outermost first. Read-only: layout draws a tag
	 * for each level, but saving writes only the control each run keeps in `contentControl`.
	 */
	outerContentControls?: ContentControl[];
	/** Hyperlink target for this run, from `w:hyperlink` (or a simple `HYPERLINK` field). */
	link?: HyperlinkInfo;
	/** Bidirectional embedding (`w:dir`) and override (`w:bdo`) wrappers around this run, outermost first. */
	bidiControls?: readonly import('../text/bidi').BidiControl[];
}
