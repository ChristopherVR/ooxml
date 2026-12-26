// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { StNumberFormat } from './generated/wml-simple-types';
import type { NumberTypography } from './number-typography';
import type { SignedTwips, Twips } from './units';
/** Character formatting of a level's marker (`w:lvl/w:rPr`); absent fields follow the paragraph's text. */
export interface NumberingMarkerFormat extends NumberTypography {
	fontFamily?: string;
	/** `w:sz` in half-points. */
	fontSizeHalfPoints?: number;
	bold?: boolean;
	italic?: boolean;
	/** `#rrggbb`; automatic colour is represented by omission. */
	color?: string;
	textScene3d?: import('./model-run').TextRun['textScene3d'];
	/** `w:u`: whether the level underlines the number (only the level does, in Word 16). */
	underline?: boolean;
	strike?: boolean;
	doubleStrike?: boolean;
	caps?: boolean;
}
/** A `w:numPicBullet` picture: the image part resolved through the numbering part's relationships. */
export interface NumberingPictureBullet {
	/** `w:numPicBulletId`. */
	id: string;
	/** Package part of the image, such as `word/media/image1.png`. Bytes live in the loaded media map. */
	partName: string;
	contentType: string;
	/** Authored shape size in points (VML `style` width/height or the drawing extent), when present. */
	widthPt?: number;
	heightPt?: number;
	/** VML numbering picture scales relative to the physical height of its embedded picture. */
	legacyVml?: true;
	intrinsicHeightPt?: number;
}
/** A single `w:lvl` definition, fully resolved from an abstractNum (and any lvlOverride). */
/** `w:legacy`: Word 6 style spacing. It applies only when `enabled` (`w:legacy` is on). */
export interface NumberingLegacySpacing {
	enabled?: true;
	/** `w:legacyIndent`: the text starts this far after the start of the number. */
	indentTwips?: Twips;
	/** `w:legacySpace`: the least space between the end of the number and the text. */
	spaceTwips?: Twips;
}
export interface NumberingLevelDefinition {
	/** 0-based `w:ilvl`. */
	level: number;
	start: number;
	/**
	 * Parser provenance: absent w:start uses fallback 1. Other start values are authored edits;
	 * remove this flag to author an explicit 1. Programmatic values without the flag are explicit.
	 */
	startWasOmitted?: true;
	/** `w:numFmt/@w:val` (`ST_NumberFormat`), such as `decimal`, `bullet`, `lowerRoman`. Invalid values fall back to `decimal` with a parse warning. */
	numFmt: StNumberFormat;
	/**
	 * `w:numFmt/@w:format` of a `custom` level (MS-DOCX 2.4), such as `001, 002, 003, ...`. Word
	 * writes a custom level inside `mc:AlternateContent` with a `decimal` fallback.
	 */
	numFmtFormat?: string;
	/** Raw `w:lvlText/@w:val`, with `%1`..`%9` placeholders (1-based ancestor levels) or a bullet glyph. */
	lvlText: string;
	/** Paragraph style associated with this level (`w:pStyle`). */
	paragraphStyleId?: string;
	lvlJc?: 'left' | 'center' | 'right';
	indentLeftTwips?: SignedTwips;
	hangingTwips?: Twips;
	firstLineTwips?: Twips;
	/** `w:isLgl`: render every placeholder in this level's marker as Decimal Number regardless of format. */
	isLgl?: boolean;
	/** `w:lvlRestart/@w:val`: one-based higher-level restart trigger; 0 means never. Omitted defaults to the previous level. */
	lvlRestart?: number;
	/** Marker-to-text separator from `w:suff` (defaults to `tab`). */
	suffix?: 'tab' | 'space' | 'none';
	/** Explicit tab stop for the marker's tab suffix (`w:pPr/w:tabs/w:tab`, `w:val="num"`). */
	tabStopTwips?: Twips;
	/** `w:legacy` element, kept whether or not it is switched on. */
	legacy?: NumberingLegacySpacing;
	/** `w:lvlPicBulletId`: the `NumberingCatalog.pictureBullets` entry drawn as this level's marker. */
	pictureBulletId?: string;
	/** Marker formatting from `w:rPr`. */
	markerFormat?: NumberingMarkerFormat;
}
export interface AbstractNumDefinition {
	id: string;
	/** `w:name`: optional list template name (resolved by `LISTNUM` fields). */
	name?: string;
	levels: Record<number, NumberingLevelDefinition>;
	/** `w:numStyleLink`: the numbering style whose list supplies this definition's levels. */
	numStyleLink?: string;
	/** `w:styleLink`: the numbering style this definition is the list of. */
	styleLink?: string;
	/**
	 * The `numId` named by the `numStyleLink` style's `w:numPr`, resolved from `styles.xml` on load.
	 * The levels of that list's definition replace this definition's own (Word draws them).
	 */
	linkedNumId?: string;
	/**
	 * `w:multiLevelType w:val="singleLevel"`: Word numbers every `w:ilvl` of such a list with its
	 * level 0 (counter, text and indents), even when deeper levels are defined.
	 */
	singleLevel?: true;
}
export interface NumLevelOverride {
	startOverride?: number;
	lvl?: NumberingLevelDefinition;
}
export interface NumDefinition {
	id: string;
	abstractNumId: string;
	levelOverrides?: Record<number, NumLevelOverride>;
	/**
	 * The id of a list that was made in a shared document, in a model the editor hands out: there it
	 * has a small number, as in a file. A host that gives the model back keeps it, so that the list
	 * goes on as the same one. Not written to the file.
	 */
	roomId?: string;
}
/** Parsed source numbering: additive definitions and supported instance start overrides can be saved. */
export interface NumberingCatalog {
	abstractNums: Record<string, AbstractNumDefinition>;
	nums: Record<string, NumDefinition>;
	/** `w:numPicBullet` pictures by id. Existing ones are preserved and may be referenced by new levels. */
	pictureBullets?: Record<string, NumberingPictureBullet>;
	/**
	 * Set when other people define lists in the document at the same time: the id of a new one is
	 * drawn at random then, as "the next free one" would name two lists. Holds the ids that the text
	 * of the opened file names without a definition, which no new list gets. Not written to the file,
	 * and not in a model that the editor hands out, where these lists have small numbers.
	 */
	shared?: readonly string[];
	warnings: string[];
}
/** A computed, render-only list marker for one paragraph. Never written back to the model. */
export interface ParagraphListLabel {
	numId: string;
	level: number;
	/** Marker text with `%n` placeholders already substituted (no trailing suffix). */
	text: string;
	/** The level uses a bullet instead of a numbering format. */
	bullet?: true;
	suffix: 'tab' | 'space' | 'none';
	/** Alignment of the marker around the paragraph's first-line position. */
	alignment?: 'left' | 'center' | 'right';
	indentLeftTwips?: SignedTwips;
	hangingTwips?: Twips;
	firstLineTwips?: Twips;
	tabStopTwips?: Twips;
	/** Set only for an enabled `w:legacy` level: the text starts by these rules, not at a tab stop. */
	legacy?: NumberingLegacySpacing;
	markerFormat?: NumberingMarkerFormat;
	/** Picture bullet drawn in place of the marker text. */
	picture?: NumberingPictureBullet;
}
