// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// One typed view of the layout compatibility settings in `word/settings.xml` (`w:compat`), and
// named predicates for every layout rule that depends on them, so the layout engine never compares
// raw mode numbers. Word writes `compatibilityMode` ([MS-DOCX]) as 11 (Word 2003), 12 (2007),
// 14 (2010) or 15 (2013 and later); a document without one is treated as legacy.
import { children, first, getW, type XmlElement } from './xml';
import { onOffElement, parseOnOff } from './simple-types';
import type { RunFormatting } from './run-style-model';
import { themeFontTarget } from './theme-model';
import { isDoubleByteFont } from './balanced-space-width';

export const WORD_COMPAT_URI = 'http://schemas.microsoft.com/office/word';

/** The `w:compat` values the document model keeps. */
export interface CompatibilitySettings {
	/** `w:compatSetting[@w:name="compatibilityMode"]`, a positive integer. */
	compatibilityMode?: number;
	enableOpenTypeFeatures?: boolean;
	overrideTableStyleFontSizeAndJustification?: boolean;
	/** `w:compat/w:doNotUseHTMLParagraphAutoSpacing`. */
	doNotUseHtmlParagraphAutoSpacing?: boolean;
	doNotExpandShiftReturn?: boolean;
	/** `w:compat/w:noLeading`: lines leave out the font's leading past its Windows ascent and descent. */
	noLeading?: boolean;
	/** `w:compat/w:balanceSingleByteDoubleByteWidth`: runs of spaces take an average character's width. */
	balanceSingleByteDoubleByteWidth?: boolean;
	/** `w:compat/w:adjustLineHeightInTable`: use the section line grid in table cells. */
	adjustLineHeightInTable?: boolean;
	forgetLastTabAlignment?: boolean;
	splitPageBreakAndParagraphMark?: boolean;
	doNotBreakWrappedTables?: boolean;
	useWord2013TrackBottomHyphenation?: boolean;
	allowHyphenationAtTrackBottom?: boolean;
}

/** `modern` is compatibility mode 15 and later; `legacy` is 11 to 14 and an absent mode. */
export type CompatibilityGeneration = 'modern' | 'legacy';

export interface CompatibilityProfile {
	generation: CompatibilityGeneration;
	/** The saved mode number, when the document has one. */
	mode?: number;
	/** Legacy `w:compat` child options. */
	doNotUseHtmlParagraphAutoSpacing: boolean;
	doNotExpandShiftReturn: boolean;
	forgetLastTabAlignment: boolean;
}

/** Reads the compatibility mode and legacy options from `w:settings/w:compat`. */
export function readCompatibilitySettings(compat: XmlElement | undefined): CompatibilitySettings {
	if (!compat) return {};
	const settings = children(compat, 'compatSetting');
	const value = (name: string) =>
		getW(
			settings.find((item) => getW(item, 'name') === name && getW(item, 'uri') === WORD_COMPAT_URI),
			'val',
		);
	const mode = Number(value('compatibilityMode'));
	const openType = parseOnOff(value('enableOpenTypeFeatures'));
	const override = parseOnOff(value('overrideTableStyleFontSizeAndJustification'));
	const trackBottomHyphenation = parseOnOff(value('useWord2013TrackBottomHyphenation'));
	const allowBottomHyphenation = parseOnOff(value('allowHyphenationAtTrackBottom'));
	return {
		...(Number.isInteger(mode) && mode > 0 ? { compatibilityMode: mode } : {}),
		...(openType === undefined ? {} : { enableOpenTypeFeatures: openType }),
		...(override === undefined ? {} : { overrideTableStyleFontSizeAndJustification: override }),
		...(trackBottomHyphenation === undefined
			? {}
			: { useWord2013TrackBottomHyphenation: trackBottomHyphenation }),
		...(allowBottomHyphenation === undefined
			? {}
			: { allowHyphenationAtTrackBottom: allowBottomHyphenation }),
		...(onOffElement(first(compat, 'doNotUseHTMLParagraphAutoSpacing')) === true
			? { doNotUseHtmlParagraphAutoSpacing: true }
			: {}),
		...(onOffElement(first(compat, 'forgetLastTabAlignment')) === true
			? { forgetLastTabAlignment: true }
			: {}),
		...(onOffElement(first(compat, 'doNotExpandShiftReturn')) === true
			? { doNotExpandShiftReturn: true }
			: {}),
		...(onOffElement(first(compat, 'noLeading')) === true ? { noLeading: true } : {}),
		...(onOffElement(first(compat, 'balanceSingleByteDoubleByteWidth')) === true
			? { balanceSingleByteDoubleByteWidth: true }
			: {}),
		...(onOffElement(first(compat, 'adjustLineHeightInTable')) === true
			? { adjustLineHeightInTable: true }
			: {}),
		...(onOffElement(first(compat, 'splitPgBreakAndParaMark')) === true
			? { splitPageBreakAndParagraphMark: true }
			: {}),
		...(onOffElement(first(compat, 'doNotBreakWrappedTables')) === true
			? { doNotBreakWrappedTables: true }
			: {}),
	};
}

/** The layout profile of a document model (or of the settings read from its package). */
export function compatibilityProfile(settings: CompatibilitySettings): CompatibilityProfile {
	const mode = settings.compatibilityMode;
	return {
		generation: mode !== undefined && mode >= 15 ? 'modern' : 'legacy',
		...(mode !== undefined ? { mode } : {}),
		doNotUseHtmlParagraphAutoSpacing: settings.doNotUseHtmlParagraphAutoSpacing === true,
		doNotExpandShiftReturn: settings.doNotExpandShiftReturn === true,
		forgetLastTabAlignment: settings.forgetLastTabAlignment === true,
	};
}

/**
 * [MS-DOCX] `overrideTableStyleFontSizeAndJustification` as Word applies it: an absent setting is
 * on in compatibility mode 15 and off before it (and in a document with no mode), measured with
 * Word 16 (`tables-layout` s08, s19, s35, s36, s40, s41).
 */
export function overridesTableStyleFontSizeAndJustification(
	settings: Pick<
		CompatibilitySettings,
		'compatibilityMode' | 'overrideTableStyleFontSizeAndJustification'
	>,
): boolean {
	return (
		settings.overrideTableStyleFontSizeAndJustification ?? (settings.compatibilityMode ?? 0) >= 15
	);
}

/** Word 2010's OpenType features are opt-in. Later compatibility modes enable them by default. */
export function enablesOpenTypeFeatures(settings: CompatibilitySettings): boolean {
	return settings.enableOpenTypeFeatures ?? (settings.compatibilityMode ?? 15) >= 15;
}

/**
 * `doNotUseHTMLParagraphAutoSpacing`: adjacent paragraph spacing adds the space after and before
 * instead of keeping the larger, and auto spacing reads the twips. Measured in modes 12, 14 and 15.
 */
export function addsParagraphSpacing(profile: CompatibilityProfile): boolean {
	return profile.doNotUseHtmlParagraphAutoSpacing;
}

/** Word 2003 through 2010 can omit the last aligned tab's width when aligning the line (#634). */
export function forgetsLastTabAlignment(profile: CompatibilityProfile): boolean {
	return profile.generation === 'legacy' && profile.forgetLastTabAlignment;
}

/** Word's modern justification can squeeze word spaces to fit an extra word. */
export function squeezesJustifiedSpaces(profile: CompatibilityProfile): boolean {
	return profile.generation === 'modern';
}

/** The `w:characterSpacingControl` values that compress punctuation (`doNotCompress` is the default). */
export type PunctuationCompression = 'compressPunctuation' | 'compressPunctuationAndJapaneseKana';

/** `w:settings/w:characterSpacingControl` when it compresses punctuation, else `undefined`. */
export function readPunctuationCompression(
	settings: XmlElement | null | undefined,
): PunctuationCompression | undefined {
	const value = settings ? getW(first(settings, 'characterSpacingControl'), 'val') : undefined;
	return value === 'compressPunctuation' || value === 'compressPunctuationAndJapaneseKana'
		? value
		: undefined;
}

/**
 * Before mode 15, a document that compresses punctuation and takes its default East Asian font
 * from the theme lets every line, whatever its alignment, squeeze its spaces to keep its last word:
 * each space may shrink down to half its font's average character width (`OS/2` `xAvgCharWidth`)
 * (#751). Measured in Word 16 in modes 11, 12, 14 and with no mode, with `minorEastAsia` and
 * `majorEastAsia`: a theme slot of another script (`minorHAnsi`), `doNotCompress` and mode 15 never
 * squeeze; a run's own East Asian font changes nothing. A double-byte font named in the document
 * defaults (MS Mincho, SimSun, 宋体) squeezes as the theme does; another name (Arial, an unknown
 * font) does not.
 */
export function squeezesSpacesToHalfAverageWidth(
	profile: CompatibilityProfile,
	characterSpacingControl: PunctuationCompression | undefined,
	docDefaults: RunFormatting | undefined,
): boolean {
	if (profile.generation !== 'legacy' || !characterSpacingControl) return false;
	const theme = docDefaults?.fontTheme?.eastAsia;
	if (theme === undefined) return isDoubleByteFont(docDefaults?.fontFamilyEastAsia);
	return themeFontTarget(theme, 'eastAsia') === 'eastAsia';
}

/**
 * Before mode 15 a tab that reaches past the line's right limit stays on its line, and the rest of
 * that line goes on past the margin without wrapping (Word 16, compatibility mode 14).
 */
export function keepsTabsPastTheMargin(profile: CompatibilityProfile): boolean {
	return profile.generation === 'legacy';
}

/** Word mode 15 moves an anchor with its wrapping float when the float exceeds the text area. */
export function keepsWrappingFloatsAboveBottomMargin(profile: CompatibilityProfile): boolean {
	return profile.mode === 15;
}

/**
 * A `pageBreakBefore` paragraph at the top of a page keeps its space before, and so does a
 * paragraph that opens with a page break (#431). Measured: kept in modes 11, 12 and 14, dropped in 15; other modes (including later numbers) keep the legacy rule
 * until they are measured.
 */
export function keepsSpaceBeforePageBreak(profile: CompatibilityProfile): boolean {
	return profile.mode !== 15;
}

/**
 * Mode 15 fits a body paragraph's last space after above the separator of the page's notes, moving
 * the paragraph (or a whole keep-with-next follower) to the next page when it would reach it
 * (#1067). Modes 11, 12 and 14 let the space after run into the separator, as it runs past the
 * bottom margin, and keep the paragraph on its page (#1095). Measured with Word 16.
 */
export function fitsSpaceAfterAboveNotes(profile: CompatibilityProfile): boolean {
	return profile.generation === 'modern';
}

/** Modes below 15 move a keepNext paragraph whole when its follower has to move (#637). */
export function keepsKeepNextParagraphsWhole(profile: CompatibilityProfile): boolean {
	return profile.mode !== undefined && profile.generation === 'legacy';
}

/**
 * Native mode 15 footnote layout: the separator repeats the normal story on continued pages and
 * `w:footnotePr/w:numCols` gives the notes their own columns. Only mode 15 has been measured.
 */
export function usesModernFootnoteLayout(profile: CompatibilityProfile): boolean {
	return profile.mode === 15;
}

/** Modes 12 and 14 (measured) ignore the footnote column count and attach notes to body columns. */
export function attachesFootnotesToBodyColumns(profile: CompatibilityProfile): boolean {
	return profile.mode === 12 || profile.mode === 14;
}

/**
 * AutoFit tables size against the text column plus the first cell's left margin, and a percentage
 * width against the column plus both outer cell margins. Measured in modes 12, 14 and with no
 * mode (table-autofit fixtures); mode 15 sizes against the column itself.
 */
export function autofitOverhangsCellMargins(profile: CompatibilityProfile): boolean {
	return profile.generation === 'legacy';
}

/**
 * `layoutInCell="0"` puts a floating object anchored in a table cell on the page; from mode 15
 * Word lays every such object out in its cell. Measured in modes 14 and 15 (cell-floats fixtures).
 */
export function honoursLayoutInCell(profile: CompatibilityProfile): boolean {
	return profile.generation === 'legacy';
}
