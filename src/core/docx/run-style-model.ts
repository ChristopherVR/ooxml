import type { StyleMetadata } from './style-metadata';
// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { TextRun } from './model';

/** Direct run properties supported by the editor for style/default resolution, in native Word units. */
export type RunFormatting = Pick<
	TextRun,
	| 'bold'
	| 'italic'
	| 'underline'
	| 'underlineStyle'
	| 'underlineColor'
	| 'underlineColorTheme'
	| 'strike'
	| 'doubleStrike'
	| 'outline'
	| 'shadow'
	| 'emboss'
	| 'imprint'
	| 'caps'
	| 'smallCaps'
	| 'vanish'
	| 'noProof'
	| 'language'
	| 'highlight'
	| 'verticalAlign'
	| 'fontSize'
	| 'fontFamily'
	| 'fontFamilyHAnsi'
	| 'fontHAnsiInherited'
	| 'fontHAnsiTheme'
	| 'fontFamilyEastAsia'
	| 'fontFamilyComplexScript'
	| 'fontHint'
	| 'forceComplexScript'
	| 'fontSizeComplexScript'
	| 'boldComplexScript'
	| 'italicComplexScript'
	| 'fontTheme'
	| 'color'
	| 'colorTheme'
	| 'characterSpacingTwips'
	| 'snapToGrid'
	| 'textScalePercent'
	| 'fitText'
	| 'emphasis'
	| 'eastAsianLayout'
	| 'ligatures'
	| 'numSpacing'
	| 'numForm'
	| 'textShadow'
	| 'textGlow'
	| 'textReflection'
	| 'textOutline'
	| 'textFill'
	| 'stylisticSets'
	| 'contextualAlternates'
	| 'textScene3d'
	| 'kerningHalfPoints'
	| 'positionHalfPoints'
	| 'textBorder'
	| 'shadingFill'
	| 'shadingThemeFill'
>;
/** A `styles.xml` style carrying run formatting: a character style, or a paragraph style's `w:rPr`. */
export interface CharacterStyleDefinition extends StyleMetadata {
	type: 'character' | 'paragraph';
	/** `w:link`; the paired style of the opposite kind sharing this style's look. */
	linkedStyle?: string;
	formatting: RunFormatting;
	/** `w:rPr/w:lang/@w:eastAsia`, which selects the kinsoku set of the style's text. */
	eastAsiaLanguage?: string;
	/** `w:rPr/w:lang/@w:bidi`, the language of the style's complex-script text. */
	bidiLanguage?: string;
}
/** Parsed run-level style data (docDefaults `rPrDefault` plus character/paragraph style `rPr`). */
export interface RunStyleCatalog {
	docDefaults: RunFormatting;
	/** No document-level default w:rPr was declared in the styles part. */
	usesImplicitRunDefaults?: true;
	/** `w:rPrDefault`'s `w:lang/@w:eastAsia`. */
	docDefaultsEastAsiaLanguage?: string;
	/** `w:rPrDefault`'s `w:lang/@w:bidi`. */
	docDefaultsBidiLanguage?: string;
	styles: Record<string, CharacterStyleDefinition>;
	/** Ids of styles kept as source XML, such as numbering styles. */
	reservedStyleIds?: string[];
	warnings: string[];
}
