import { parseArgbHex } from '../../color/hex-rgb';
import type { CellRange } from '../../xlsx/address';
import { resolveColor } from '../../xlsx/layout/colors';
import type { Color } from '../../xlsx/model';
import type { StylePatch } from '../../xlsx/styles';
import { editAreas } from './excel-areas';
import { commonProperty } from './excel-values';
import { VbaHostError, type VbaHostObjects } from './host-objects';
import { officeLong } from './office';
import { color, colorKey } from './excel-format-values';
import { fontMembers, fontPatch, flag, readFont, underlineConstants } from './excel-font-values';
import type { ExcelInteriorExtras } from './excel-extras';
import type { VbaWorksheetPort } from './office-excel';
import type { VbaWireObject, VbaWireValue } from './wire';

export { underlineConstants };

export function defineFormatClasses(objects: VbaHostObjects, interior?: readonly string[]) {
	for (const name of ['Font', 'Interior']) {
		const fields = name === 'Font' ? fontMembers : (interior ?? ['Color']);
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

function patch(field: string, value: VbaWireValue): StylePatch | undefined {
	if (field === 'Fill')
		return { fill: { type: 'pattern', pattern: 'solid', fgColor: color(value, false) } };
	if (field === 'WrapText') return { alignment: { wrapText: flag(value) } };
	const font = fontPatch(field, value);
	return font && { font };
}

type Style = ReturnType<NonNullable<VbaWorksheetPort['cellStyle']>>;

function readStyle({ style, defaultFont, theme }: Style, field: string): number | boolean | string {
	if (field === 'WrapText') return !!style.alignment?.wrapText;
	return readFont(style.font, defaultFont, theme, field);
}

function colorSource(style: Style['style'], interior: boolean): Color | undefined {
	if (!interior) return style.font.color;
	const { fill } = style;
	if (fill.type !== 'pattern') throw new VbaHostError(1004);
	if (fill.pattern === 'none') return undefined;
	return fill.pattern === 'solid' ? (fill.fgColor ?? fill.bgColor) : fill.bgColor;
}

export function rangeFormat(
	objects: VbaHostObjects,
	sheet: VbaWorksheetPort,
	areas: readonly CellRange[],
	common: (read: (piece: CellRange) => VbaWireValue) => VbaWireValue,
	input: { readOnly(): boolean; extras?: { interior?: ExcelInteriorExtras } },
	application: () => VbaWireObject,
	parent: () => VbaWireObject,
) {
	const read = (field: string): VbaWireValue => {
		if (!sheet.cellStyle) throw new VbaHostError(438);
		if (field === 'Color' || field === 'Fill') {
			const interior = field === 'Fill';
			let color: number | undefined;
			const result = common((area) =>
				commonProperty(area, (r, c) => {
					const { style, theme } = sheet.cellStyle!(r, c);
					const source = colorSource(style, interior);
					if (color === undefined) {
						const rgb = parseArgbHex(
							resolveColor(source, theme) ?? (interior ? 'FFFFFF' : '000000'),
						)!;
						color = rgb[0] | (rgb[1] << 8) | (rgb[2] << 16);
					}
					return colorKey(source);
				}),
			);
			if (result.t === 'null') return interior ? { t: 'double', v: 0 } : result;
			return { t: 'double', v: color! };
		}
		const value = common((area) =>
			commonProperty(area, (r, c) => readStyle(sheet.cellStyle!(r, c), field)),
		);
		return field === 'Underline' && value.t === 'double' ? officeLong(value.v) : value;
	};
	const write = (field: string, value: VbaWireValue) => {
		if (input.readOnly()) throw new VbaHostError(1004);
		if (!sheet.applyStyle) throw new VbaHostError(438);
		const update = patch(field, value);
		if (update) editAreas(sheet, areas, (area) => sheet.applyStyle!(area, update));
	};
	const object = (name: 'Font' | 'Interior') => {
		const field = (key: string) => (name === 'Interior' ? 'Fill' : key);
		const interior = name === 'Interior' ? input.extras?.interior : undefined;
		return objects.add(name, {
			get: (key) =>
				key === 'Application'
					? application()
					: key === 'Parent'
						? parent()
						: interior
							? interior.read(sheet, key, common)
							: read(field(key)),
			let: (key, _args, value) => {
				if (!interior) return write(field(key), value);
				if (input.readOnly()) throw new VbaHostError(1004);
				interior.write(sheet, areas, key, value);
			},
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
