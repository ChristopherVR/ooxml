// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import { isWordLanguageId } from './language';
import { readEastAsianLayout } from './east-asian-layout';
import type { RunFormatting } from './run-style-model';
import type { TextRun } from './model';
import {
	isStHighlightColor,
	isStEm,
	isStTheme,
	isStThemeColor,
	isStVerticalAlignRun,
} from './generated/wml-simple-types';
import { enumValue } from './parse-diagnostics';
import {
	onOffElement,
	parseHalfPoints,
	parseInteger,
	parseTwips,
	parseRgbColor,
	parseSignedTwips,
	parseSignedHalfPoints,
	parseTextScale,
	parseTintShade,
	parseUnsignedInteger,
} from './simple-types';
import { firstWordChildren, getW, type XmlElement } from './xml';
import { first } from '../xml/index';
import { isWordUnderlineStyle } from './underline';
import { borderSide } from './table-borders';
import { WORD_2010_NS } from './ligatures';
import { parseOpenTypeRunProperties } from './number-typography';
import { parseTextEffects } from './text-effects';
import { THEME_FONT_ATTRIBUTES } from './theme-model';
import {
	readScene3DValues,
	readText3DValues,
	type ThreeDReader,
} from '../drawingml/read-3d-values';

const wordText3dReader: ThreeDReader<XmlElement> = {
	attribute: (node, name) => node?.getAttributeNS(WORD_2010_NS, name),
	child: (node, name) => first(node, name, WORD_2010_NS),
};

/** 3-D effects are authored in ordinary run properties and in list marker run properties. */
export function parseTextScene3d(props: XmlElement): TextRun['textScene3d'] {
	const scene = first(props, 'scene3d', WORD_2010_NS);
	const shape = first(props, 'props3d', WORD_2010_NS);
	return scene
		? {
				scene: readScene3DValues(scene, wordText3dReader),
				...(shape && { shape: readText3DValues(shape, wordText3dReader) }),
			}
		: undefined;
}

/** Parsed snapshots allocate fresh objects; compare values before rewriting opaque XML. */
export function runPropertyChanged(
	run: TextRun,
	base: TextRun | undefined,
	key: keyof TextRun,
): boolean {
	return (
		!base || (run[key] !== base[key] && JSON.stringify(run[key]) !== JSON.stringify(base[key]))
	);
}

/** Direct properties shared by ordinary runs and restored formatting snapshots. */
export function parseDirectRunProperties(
	props: XmlElement | undefined,
): RunFormatting & Pick<TextRun, 'eastAsiaLanguage' | 'bidiLanguage' | 'rtl' | 'style'> {
	if (!props) return {};
	const properties = firstWordChildren(props);
	const result: ReturnType<typeof parseDirectRunProperties> = parseIndexedRunProperties(
		props,
		properties,
	);
	const language = properties.get('lang');
	for (const [attribute, key] of [
		['eastAsia', 'eastAsiaLanguage'],
		['bidi', 'bidiLanguage'],
	] as const) {
		const value = getW(language, attribute);
		if (value !== undefined && readableLanguage(value)) result[key] = value;
	}
	const rtl = onOffElement(properties.get('rtl'));
	if (rtl !== undefined) result.rtl = rtl;
	const style = getW(properties.get('rStyle'), 'val');
	if (style) result.style = style;
	return result;
}

/**
 * A language the model can carry. Another producer's value that is none (`w:val="undefined"`,
 * 4237) stays in the run's source properties: in the model it made every save of an edit fail
 * validation.
 */
const readableLanguage = (value: string) => value === '' || isWordLanguageId(value);

/** Shared `w:rPr` -> `RunFormatting` parsing, used for direct runs, docDefaults and style catalogs. */
export function parseRunProperties(props: XmlElement | undefined): RunFormatting {
	return props ? parseIndexedRunProperties(props, firstWordChildren(props)) : {};
}

/** A theme colour reference: `name` and its tint and shade, which `color`, `u` and `shd` share. */
function themeReference(node: XmlElement | undefined, name: string): TextRun['colorTheme'] {
	const token = enumValue(isStThemeColor, getW(node, name), `w:${name}`);
	if (!token) return undefined;
	const part = name.replace('Color', '');
	const tint = parseTintShade(getW(node, `${part}Tint`));
	const shade = parseTintShade(getW(node, `${part}Shade`));
	return { token, ...(tint !== undefined && { tint }), ...(shade !== undefined && { shade }) };
}

function parseIndexedRunProperties(
	props: XmlElement,
	properties: ReadonlyMap<string, XmlElement>,
): RunFormatting {
	const result: RunFormatting = {};
	const language = getW(properties.get('lang'), 'val');
	if (language !== undefined && readableLanguage(language)) result.language = language;
	parseTextEffects(props, result);
	const textScene = parseTextScene3d(props);
	if (textScene) result.textScene3d = textScene;
	parseOpenTypeRunProperties(props, result);
	// Toggles are kept when explicitly off too (`w:val="0"`): that cancels a style's value.
	for (const [local, key] of [
		['b', 'bold'],
		['i', 'italic'],
		['bCs', 'boldComplexScript'],
		['iCs', 'italicComplexScript'],
		['cs', 'forceComplexScript'],
		['caps', 'caps'],
		['smallCaps', 'smallCaps'],
		['vanish', 'vanish'],
		['noProof', 'noProof'],
		['strike', 'strike'],
		['dstrike', 'doubleStrike'],
		['outline', 'outline'],
		['shadow', 'shadow'],
		['emboss', 'emboss'],
		['imprint', 'imprint'],
		['snapToGrid', 'snapToGrid'],
	] as const) {
		const value = onOffElement(properties.get(local));
		if (value !== undefined) result[key] = value;
	}
	const underline = properties.get('u');
	// `w:u` carries an underline style (`ST_Underline`) in `w:val`, not an on/off value.
	const underlineValue = getW(underline, 'val')?.toLowerCase();
	if (underline && /^(none|0|false|off)$/.test(underlineValue ?? '')) result.underline = false;
	else if (underline) {
		result.underline = true;
		if (underlineValue && isWordUnderlineStyle(underlineValue) && underlineValue !== 'single')
			result.underlineStyle = underlineValue;
		const color = parseRgbColor(getW(underline, 'color'));
		if (color) result.underlineColor = color;
		const theme = themeReference(underline, 'themeColor');
		if (theme) result.underlineColorTheme = theme;
	}
	const highlight = enumValue(
		isStHighlightColor,
		getW(properties.get('highlight'), 'val'),
		'w:highlight',
	);
	if (highlight) result.highlight = highlight;
	const verticalAlign = getW(properties.get('vertAlign'), 'val');
	if (isStVerticalAlignRun(verticalAlign)) result.verticalAlign = verticalAlign;
	const fonts = properties.get('rFonts');
	const family = getW(fonts, 'ascii') ?? getW(fonts, 'hAnsi');
	if (family) result.fontFamily = family;
	const hAnsi = getW(fonts, 'hAnsi');
	if (hAnsi && family && hAnsi !== family) result.fontFamilyHAnsi = hAnsi;
	// An ASCII font alone leaves the hAnsi font to the styles (attributes override one by one).
	else if (family && !hAnsi) result.fontHAnsiInherited = true;
	const eastAsia = getW(fonts, 'eastAsia');
	if (eastAsia) result.fontFamilyEastAsia = eastAsia;
	if (getW(fonts, 'hint') === 'eastAsia') result.fontHint = 'eastAsia';
	const complexScript = getW(fonts, 'cs');
	if (complexScript) result.fontFamilyComplexScript = complexScript;
	const fontTheme: RunFormatting['fontTheme'] = {};
	for (const script of ['ascii', 'hAnsi', 'eastAsia', 'cs'] as const) {
		const [xmlKey, suffix] = THEME_FONT_ATTRIBUTES[script];
		const value = getW(fonts, xmlKey);
		if (!isStTheme(value)) continue;
		const role = value.startsWith('major') ? 'major' : 'minor';
		const usesLatin = script === 'ascii' || script === 'hAnsi';
		fontTheme[script] =
			value === `${role}${suffix}` ||
			(usesLatin && (value.endsWith('Ascii') || value.endsWith('HAnsi')))
				? role
				: value;
	}
	if (Object.keys(fontTheme).length) result.fontTheme = fontTheme;
	const color = properties.get('color');
	const value = getW(color, 'val');
	const ink = value === 'auto' ? value : parseRgbColor(value);
	if (ink) result.color = ink;
	const colorTheme = themeReference(color, 'themeColor');
	if (colorTheme) result.colorTheme = colorTheme;
	for (const [local, key, parse, perUnit = 1] of [
		['sz', 'fontSize', parseHalfPoints, 2],
		['szCs', 'fontSizeComplexScript', parseHalfPoints, 2],
		['spacing', 'characterSpacingTwips', parseSignedTwips],
		['kern', 'kerningHalfPoints', parseHalfPoints],
		['position', 'positionHalfPoints', parseSignedHalfPoints],
	] as const) {
		const measure = parse(getW(properties.get(local), 'val'));
		if (measure !== undefined) (result as Record<string, number>)[key] = measure / perUnit;
	}
	const scaleElement = properties.get('w');
	const scale = scaleElement ? parseTextScale(getW(scaleElement, 'val') ?? '100') : undefined;
	if (scale !== undefined) result.textScalePercent = scale;
	const mark = getW(properties.get('em'), 'val');
	if (isStEm(mark)) result.emphasis = mark;
	const eastAsian = properties.get('eastAsianLayout');
	const layout = eastAsian && readEastAsianLayout(eastAsian);
	if (layout) result.eastAsianLayout = layout;
	const fit = properties.get('fitText');
	if (fit) {
		const widthTwips = parseTwips(getW(fit, 'val'));
		const id = parseInteger(getW(fit, 'id'));
		if (widthTwips !== undefined)
			result.fitText = { widthTwips, ...(id !== undefined ? { id } : {}) };
	}
	const border = properties.get('bdr');
	const textBorder = borderSide(border);
	if (textBorder) {
		const space = parseUnsignedInteger(getW(border, 'space'));
		if (space !== undefined) textBorder.spacePoints = space;
		result.textBorder = textBorder;
	}
	const shd = properties.get('shd');
	const fill = parseRgbColor(getW(shd, 'fill'));
	if (fill) result.shadingFill = fill;
	const shadingTheme = themeReference(shd, 'themeFill');
	if (shadingTheme) result.shadingThemeFill = shadingTheme;
	return result;
}
