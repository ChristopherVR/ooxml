import { cellFont, fontFamilyName } from '../../xlsx/layout/style-view';
import type { Font, ThemePalette, UnderlineStyle } from '../../xlsx/model';
import { color, numeric } from './excel-format-values';
import { VbaHostError } from './host-objects';
import type { VbaWireValue } from './wire';

export const underlineConstants = {
	xlUnderlineStyleNone: -4142,
	xlUnderlineStyleSingle: 2,
	xlUnderlineStyleDouble: -4119,
	xlUnderlineStyleSingleAccounting: 4,
	xlUnderlineStyleDoubleAccounting: 5,
};
export const underlineCodes: Record<UnderlineStyle, number> = {
	single: underlineConstants.xlUnderlineStyleSingle,
	double: underlineConstants.xlUnderlineStyleDouble,
	singleAccounting: underlineConstants.xlUnderlineStyleSingleAccounting,
	doubleAccounting: underlineConstants.xlUnderlineStyleDoubleAccounting,
};
// patchStyle removes keys with explicit undefined, as for the ribbon's font controls.
export const UNSET = undefined as never;
export const fontMembers = [
	'Name',
	'Size',
	'Bold',
	'Italic',
	'Strikethrough',
	'Underline',
	'Color',
];

export function flag(value: VbaWireValue): boolean {
	if (value.t === 'boolean') return value.v;
	if (value.t === 'empty') return false;
	if (value.t === 'string') {
		if (value.v.length <= 5 && /^(true|false)$/i.test(value.v)) return value.v.length === 4;
		throw new VbaHostError(1004);
	}
	return numeric(value) !== 0;
}

function underline(value: VbaWireValue): UnderlineStyle {
	if (value.t === 'boolean') return value.v ? 'single' : UNSET;
	const code = Math.trunc(numeric(value));
	if (code === 1 || code === underlineConstants.xlUnderlineStyleNone) return UNSET;
	if (code === 3) return 'double';
	for (const [style, number] of Object.entries(underlineCodes))
		if (number === code) return style as UnderlineStyle;
	throw new VbaHostError(1004);
}

/** The font a Font property write changes, or undefined for a write that changes nothing. */
export function fontPatch(field: string, value: VbaWireValue): Partial<Font> | undefined {
	switch (field) {
		case 'Name':
			if (value.t !== 'string') throw new VbaHostError(13);
			if (value.v.length > 31 || Array.from(value.v).some((c) => c.charCodeAt(0) < 32))
				throw new VbaHostError(1004);
			if (!value.v) return undefined;
			return { name: value.v, scheme: UNSET };
		case 'Size': {
			const points = numeric(value);
			const twips = Math.round(points * 20);
			if (!(twips >= 20 && twips <= 8191)) throw new VbaHostError(1004);
			return { size: twips / 20 };
		}
		case 'Bold':
			return { bold: flag(value) };
		case 'Italic':
			return { italic: flag(value) };
		case 'Strikethrough':
			return { strike: flag(value) };
		case 'Underline':
			return { underline: underline(value) };
		case 'Color':
			return { color: color(value, true) };
		default:
			throw new VbaHostError(438);
	}
}

/** A Font property of a cell font (`font`), or of a rich-text run resolved against it. */
export function readFont(
	font: Font,
	defaultFont: Font,
	theme: ThemePalette,
	field: string,
): number | boolean | string {
	switch (field) {
		case 'Name':
			return fontFamilyName(cellFont(font, defaultFont), theme);
		case 'Size':
			return font.size ?? defaultFont.size ?? 11;
		case 'Bold':
			return !!font.bold;
		case 'Italic':
			return !!font.italic;
		case 'Strikethrough':
			return !!font.strike;
		case 'Underline':
			return font.underline
				? underlineCodes[font.underline]
				: underlineConstants.xlUnderlineStyleNone;
		default:
			throw new VbaHostError(438);
	}
}
