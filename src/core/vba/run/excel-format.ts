import type { CellRange } from '../../xlsx/address';
import { parseArgbHex } from '../../color/hex-rgb';
import { resolveColor } from '../../xlsx/layout/colors';
import { cellFont, fontFamilyName } from '../../xlsx/layout/style-view';
import type { Fill, UnderlineStyle } from '../../xlsx/model';
import type { StylePatch } from '../../xlsx/styles';
import { boundedAreas, editAreas } from './excel-areas';
import { interiorMembers, interiorWriter, readInterior } from './excel-interior';
import { commonProperty } from './excel-values';
import { VbaHostError, type VbaHostObjects } from './host-objects';
import { officeLong } from './office';
import { color, colorKey, numeric } from './excel-format-values';
import type { VbaWorksheetPort } from './office-excel';
import type { VbaWireObject, VbaWireValue } from './wire';

export const underlineConstants = {
	xlUnderlineStyleNone: -4142,
	xlUnderlineStyleSingle: 2,
	xlUnderlineStyleDouble: -4119,
	xlUnderlineStyleSingleAccounting: 4,
	xlUnderlineStyleDoubleAccounting: 5,
};
const underlineCodes: Record<UnderlineStyle, number> = {
	single: underlineConstants.xlUnderlineStyleSingle,
	double: underlineConstants.xlUnderlineStyleDouble,
	singleAccounting: underlineConstants.xlUnderlineStyleSingleAccounting,
	doubleAccounting: underlineConstants.xlUnderlineStyleDoubleAccounting,
};
// patchStyle removes keys with explicit undefined, as for the ribbon's font controls.
const UNSET = undefined as never;
const fontMembers = ['Name', 'Size', 'Bold', 'Italic', 'Strikethrough', 'Underline', 'Color'];

export function defineFormatClasses(objects: VbaHostObjects) {
	for (const name of ['Font', 'Interior']) {
		const fields = name === 'Font' ? fontMembers : interiorMembers;
		objects.defineClass({
			name,
			members: [
				...fields.map((name) => ({ name, get: true, let: true, params: [] })),
				{ name: 'Parent', get: true, params: [] },
				{ name: 'Application', get: true, params: [] },
			],
		});
	}
}

function flag(value: VbaWireValue): boolean {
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

function patch(field: string, value: VbaWireValue): StylePatch | undefined {
	switch (field) {
		case 'Name':
			if (value.t !== 'string') throw new VbaHostError(13);
			if (value.v.length > 31 || Array.from(value.v).some((c) => c.charCodeAt(0) < 32))
				throw new VbaHostError(1004);
			if (!value.v) return undefined;
			return { font: { name: value.v, scheme: UNSET } };
		case 'Size': {
			const points = numeric(value);
			const twips = Math.round(points * 20);
			if (!(twips >= 20 && twips <= 8191)) throw new VbaHostError(1004);
			return { font: { size: twips / 20 } };
		}
		case 'Bold':
			return { font: { bold: flag(value) } };
		case 'Italic':
			return { font: { italic: flag(value) } };
		case 'Strikethrough':
			return { font: { strike: flag(value) } };
		case 'Underline':
			return { font: { underline: underline(value) } };
		case 'Color':
			return { font: { color: color(value, true) } };
		case 'WrapText':
			return { alignment: { wrapText: flag(value) } };
		default:
			throw new VbaHostError(438);
	}
}

type Style = ReturnType<NonNullable<VbaWorksheetPort['cellStyle']>>;

function readStyle({ style, defaultFont, theme }: Style, field: string): number | boolean | string {
	const { font } = style;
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
		case 'WrapText':
			return !!style.alignment?.wrapText;
		default:
			throw new VbaHostError(438);
	}
}

export function rangeFormat(
	objects: VbaHostObjects,
	sheet: VbaWorksheetPort,
	areas: readonly CellRange[],
	common: (read: (piece: CellRange) => VbaWireValue) => VbaWireValue,
	input: { readOnly(): boolean },
	application: () => VbaWireObject,
	parent: () => VbaWireObject,
) {
	const read = (field: string): VbaWireValue => {
		if (!sheet.cellStyle) throw new VbaHostError(438);
		if (field === 'Color') {
			let color: number | undefined;
			const result = common((area) =>
				commonProperty(area, (r, c) => {
					const { style, theme } = sheet.cellStyle!(r, c);
					const source = style.font.color;
					if (color === undefined) {
						const rgb = parseArgbHex(resolveColor(source, theme) ?? '000000')!;
						color = rgb[0] | (rgb[1] << 8) | (rgb[2] << 16);
					}
					return colorKey(source);
				}),
			);
			return result.t === 'null' ? result : { t: 'double', v: color! };
		}
		const value = common((area) =>
			commonProperty(area, (r, c) => readStyle(sheet.cellStyle!(r, c), field)),
		);
		return field === 'Underline' && value.t === 'double' ? officeLong(value.v) : value;
	};
	const longs = new Set([
		'Pattern',
		'ColorIndex',
		'PatternColorIndex',
		'ThemeColor',
		'PatternThemeColor',
	]);
	const readFill = (field: string): VbaWireValue => {
		if (!sheet.cellStyle) throw new VbaHostError(438);
		let first: number | undefined;
		const result = common((area) =>
			commonProperty(area, (r, c) => {
				const { style, theme } = sheet.cellStyle!(r, c);
				const cell = readInterior(field, style.fill, theme);
				first ??= cell.value;
				return cell.key;
			}),
		);
		if (result.t === 'null') return field === 'Color' ? { t: 'double', v: 0 } : result;
		return longs.has(field) ? officeLong(first!) : { t: 'double', v: first! };
	};
	const writeFill = (field: string, value: VbaWireValue) => {
		if (input.readOnly()) throw new VbaHostError(1004);
		if (!sheet.applyStyle || !sheet.cellStyle) throw new VbaHostError(438);
		const change = interiorWriter(field, value);
		boundedAreas(areas);
		// One edit per area when its cells agree, else one per cell: each keeps its own pattern.
		const edits: { area: CellRange; fill: Fill }[] = [];
		for (const area of areas) {
			let uniform: { fill: Fill; key: string } | undefined;
			const cells: typeof edits = [];
			for (let row = area.start.row; row <= area.end.row; row++)
				for (let col = area.start.col; col <= area.end.col; col++) {
					const fill = change(sheet.cellStyle(row, col).style.fill);
					const key = JSON.stringify(fill);
					uniform ??= { fill, key };
					if (uniform.key !== key) uniform = { fill, key: '' };
					cells.push({ area: { start: { row, col }, end: { row, col } }, fill });
				}
			if (uniform?.key) edits.push({ area, fill: uniform.fill });
			else edits.push(...cells);
		}
		const apply = () => edits.forEach(({ area, fill }) => sheet.applyStyle!(area, { fill }));
		if (edits.length < 2) return apply();
		if (!sheet.batch) throw new VbaHostError(438);
		sheet.batch(apply);
	};
	const write = (field: string, value: VbaWireValue) => {
		if (input.readOnly()) throw new VbaHostError(1004);
		if (!sheet.applyStyle) throw new VbaHostError(438);
		const update = patch(field, value);
		if (update) editAreas(sheet, areas, (area) => sheet.applyStyle!(area, update));
	};
	const object = (name: 'Font' | 'Interior') => {
		const [get, set] = name === 'Interior' ? [readFill, writeFill] : [read, write];
		return objects.add(name, {
			get: (key) =>
				key === 'Application' ? application() : key === 'Parent' ? parent() : get(key),
			let: (key, _args, value) => set(key, value),
		});
	};
	return {
		getters: {
			Font: () => object('Font'),
			Interior: () => object('Interior'),
			WrapText: () => read('WrapText'),
			ClearFormats: (): VbaWireValue => {
				if (input.readOnly()) throw new VbaHostError(1004);
				if (!sheet.clearFormats) throw new VbaHostError(438);
				editAreas(sheet, areas, (area) => sheet.clearFormats!(area));
				return { t: 'boolean', v: true };
			},
		},
		setWrap: (value: VbaWireValue) => write('WrapText', value),
	};
}
