// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { TextRun } from './model';
import { replaceProperty, replaceToggle, type Attributes } from './replace-property';
import type { XmlDocument, XmlElement } from './xml';
import { fractionToThemeByte } from './theme-color';
import { writeEastAsianLayout } from './east-asian-layout';

/** The attributes of a theme colour reference, under the names `color` and `shd` give them. */
export function themeAttributes(theme: TextRun['colorTheme'], name: string): Attributes {
	if (!theme) return {};
	const byte = (part: number | undefined) =>
		part === undefined ? undefined : fractionToThemeByte(part);
	return {
		[name]: theme.token,
		[name.replace('Color', '') + 'Tint']: byte(theme.tint),
		[name.replace('Color', '') + 'Shade']: byte(theme.shade),
	};
}

/** On, explicitly off (`w:val="0"`, cancelling a style), or absent. */
const TOGGLES: [key: keyof TextRun, local: string][] = [
	['bold', 'b'],
	['italic', 'i'],
	['boldComplexScript', 'bCs'],
	['italicComplexScript', 'iCs'],
	['forceComplexScript', 'cs'],
	['strike', 'strike'],
	['noProof', 'noProof'],
	['caps', 'caps'],
	['smallCaps', 'smallCaps'],
	['doubleStrike', 'dstrike'],
	['outline', 'outline'],
	['shadow', 'shadow'],
	['emboss', 'emboss'],
	['imprint', 'imprint'],
	['snapToGrid', 'snapToGrid'],
	['vanish', 'vanish'],
];
/** Properties that are one `w:val`; `scale` turns a model number into the file's whole number. */
const VALUES: [key: keyof TextRun, local: string, scale?: number][] = [
	['style', 'rStyle'],
	['fontSize', 'sz', 2],
	['fontSizeComplexScript', 'szCs', 2],
	['highlight', 'highlight'],
	['verticalAlign', 'vertAlign'],
	['textScalePercent', 'w'],
	['emphasis', 'em'],
	['kerningHalfPoints', 'kern'],
	['positionHalfPoints', 'position'],
	['characterSpacingTwips', 'spacing', 1],
];

/** Writes the run properties that are a toggle, one value or a small set of attributes. */
export function setExtendedRunProperties(
	doc: XmlDocument,
	props: XmlElement,
	run: TextRun,
	changed: (key: keyof TextRun) => boolean,
): void {
	const replace = (local: string, attributes: Attributes | false | undefined) =>
		replaceProperty(doc, props, local, attributes);
	// Single and double strikethrough are exclusive in Word's UI.
	if (changed('strike') && run.strike && !run.doubleStrike) replace('dstrike', undefined);
	for (const [key, local] of TOGGLES)
		if (changed(key)) replaceToggle(doc, props, local, run[key] as boolean | undefined);
	for (const [key, local, scale] of VALUES) {
		if (!changed(key)) continue;
		const value = run[key] as string | number | undefined;
		replace(
			local,
			value !== undefined &&
				value !== '' && { val: scale ? Math.round((value as number) * scale) : value },
		);
	}
	if (changed('rtl')) replace('rtl', run.rtl !== undefined && { val: run.rtl ? '1' : '0' });
	if (changed('eastAsianLayout')) {
		replace('eastAsianLayout', undefined);
		if (run.eastAsianLayout) props.appendChild(writeEastAsianLayout(doc, run.eastAsianLayout));
	}
	if (changed('fitText'))
		replace('fitText', run.fitText && { val: run.fitText.widthTwips, id: run.fitText.id });
	if (changed('shadingFill') || changed('shadingThemeFill'))
		replace(
			'shd',
			!!(run.shadingFill || run.shadingThemeFill) && {
				val: 'clear',
				fill: run.shadingFill ? run.shadingFill.replace(/^#/, '') : 'auto',
				...themeAttributes(run.shadingThemeFill, 'themeFill'),
			},
		);
}
