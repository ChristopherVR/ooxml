// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { ThemeColorSlot } from '../drawingml/theme-model';
import type { StTheme, StThemeColor } from './generated/wml-simple-types';
import type { ThemeFormatScheme } from '../drawingml/format-scheme';
/** Theme color scheme slots (`a:clrScheme` children): the neutral DrawingML slots. */
export type { ThemeColorSlot };
/** WordprocessingML `ST_ThemeColor` tokens (generated from the schema) referenced from `w:themeColor`/`w:themeFill`. */
export type ThemeColorToken = StThemeColor;
export interface ThemeFontSet {
	latin?: string;
	eastAsia?: string;
	complexScript?: string;
	scripts?: Record<string, string>;
}
/** Parsed word/theme/theme1.xml plus word/settings.xml clrSchemeMapping; never flattened onto runs. */
export interface ThemeCatalog {
	name?: string;
	colorSchemeName?: string;
	fontSchemeName?: string;
	formatScheme?: ThemeFormatScheme;
	colors: Partial<Record<ThemeColorSlot, string>>;
	colorMapping: Partial<Record<'bg1' | 'tx1' | 'bg2' | 'tx2', ThemeColorSlot>>;
	fonts: { major: ThemeFontSet; minor: ThemeFontSet };
	/** Supplemental font scripts chosen by the document's `w:themeFontLang` settings. */
	fontScripts?: Partial<Record<'eastAsia' | 'cs', string>>;
}
/** A direct theme color reference kept alongside (not instead of) any resolved RGB fallback. */
export interface ThemeColorReference {
	token: ThemeColorToken;
	/** Fraction in [0,1], parsed from the two-digit hex byte Word stores. */
	tint?: number;
	shade?: number;
}
export type ThemeFontScript = 'ascii' | 'hAnsi' | 'eastAsia' | 'cs';
export type ThemeFontRole = 'major' | 'minor';
/** The full token is kept when its target script differs from the run's font slot. */
export type ThemeFontReference = ThemeFontRole | StTheme;
export const THEME_FONT_ATTRIBUTES = {
	ascii: ['asciiTheme', 'Ascii'],
	hAnsi: ['hAnsiTheme', 'HAnsi'],
	eastAsia: ['eastAsiaTheme', 'EastAsia'],
	cs: ['cstheme', 'Bidi'],
} as const;
export function themeFontTarget(
	reference: ThemeFontReference,
	slot: ThemeFontScript,
): 'latin' | 'eastAsia' | 'complexScript' {
	// Word 16 reads an `*Ascii` token in the East Asian or complex-script slot as that slot's
	// theme face (`+Headings Asian`, `+Body CS`); `*HAnsi` stays Latin in every slot.
	if (reference === 'major' || reference === 'minor' || reference.endsWith('Ascii')) {
		return slot === 'cs' ? 'complexScript' : slot === 'eastAsia' ? 'eastAsia' : 'latin';
	}
	if (reference.endsWith('Bidi')) return 'complexScript';
	if (reference.endsWith('EastAsia')) return 'eastAsia';
	return 'latin';
}
/** Word `ST_Underline` styles beyond the plain single-line toggle. */
export type WordUnderlineStyle =
	| 'single'
	| 'words'
	| 'double'
	| 'thick'
	| 'dotted'
	| 'dottedHeavy'
	| 'dash'
	| 'dashedHeavy'
	| 'dashLong'
	| 'dashLongHeavy'
	| 'dotDash'
	| 'dashDotHeavy'
	| 'dotDotDash'
	| 'dashDotDotHeavy'
	| 'wave'
	| 'wavyHeavy'
	| 'wavyDouble'
	| 'none';
