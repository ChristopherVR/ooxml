import { parseArgbHex } from '../../color/hex-rgb';
import type { CellRange } from '../../xlsx/address';
import { resolveColor } from '../../xlsx/layout/colors';
import type { Color, Font } from '../../xlsx/model';
import type { StylePatch } from '../../xlsx/styles';
import { boundedAreas, editAreas } from './excel-areas';
import { commonProperty } from './excel-values';
import { VbaHostError, type VbaHostObjects } from './host-objects';
import { officeLong } from './office';
import { color, colorKey } from './excel-format-values';
import { fontMembers, fontPatch, flag, readFont, underlineConstants } from './excel-font-values';
import type { ExcelCharactersExtras, ExcelExtend, ExcelInteriorExtras } from './excel-extras';
import type { VbaWorksheetPort } from './office-excel';
import type { VbaWireObject, VbaWireValue } from './wire';

export { underlineConstants };

export function defineFormatClasses(
	objects: Pick<VbaHostObjects, 'defineClass'>,
	interior?: readonly string[],
) {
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

function colorSource(style: Style['style']): Color | undefined {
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
	input: {
		readOnly(): boolean;
		extras?: { interior?: ExcelInteriorExtras; characters?: ExcelCharactersExtras };
	},
	application: () => VbaWireObject,
	parent: () => VbaWireObject,
	extend: ExcelExtend,
) {
	const read = (field: string): VbaWireValue => {
		if (!sheet.cellStyle) throw new VbaHostError(438);
		const characters = input.extras?.characters;
		// Text whose runs differ has no value of its own, whatever the other cells hold.
		let mixed = false;
		const ofFonts = <T>(r: number, c: number, cell: Font, value: (font: Font) => T): T => {
			const [first = cell, ...others] = characters?.runFonts(sheet, r, c) ?? [];
			const result = value(first);
			if (others.some((font) => value(font) !== result)) mixed = true;
			return result;
		};
		if (field === 'Color' || field === 'Fill') {
			const interior = field === 'Fill';
			let color: number | undefined;
			const result = common((area) =>
				commonProperty(area, (r, c) => {
					const { style, theme } = sheet.cellStyle!(r, c);
					const key = (source: Color | undefined) => {
						if (color === undefined) {
							const rgb = parseArgbHex(
								resolveColor(source, theme) ?? (interior ? 'FFFFFF' : '000000'),
							)!;
							color = rgb[0] | (rgb[1] << 8) | (rgb[2] << 16);
						}
						return colorKey(source);
					};
					return interior
						? key(colorSource(style))
						: ofFonts(r, c, style.font, (font) => key(font.color));
				}),
			);
			if (mixed) return { t: 'null' };
			if (result.t === 'null') return interior ? { t: 'double', v: 0 } : result;
			return { t: 'double', v: color! };
		}
		const value = common((area) =>
			commonProperty(area, (r, c) => {
				const style = sheet.cellStyle!(r, c);
				if (field === 'WrapText') return !!style.style.alignment?.wrapText;
				return ofFonts(r, c, style.style.font, (font) =>
					readFont(font, style.defaultFont, style.theme, field),
				);
			}),
		);
		if (mixed) return { t: 'null' };
		return field === 'Underline' && value.t === 'double' ? officeLong(value.v) : value;
	};
	const hasRuns = (characters: ExcelCharactersExtras) => {
		boundedAreas(areas);
		return areas.some(({ start, end }) => {
			for (let row = start.row; row <= end.row; row++)
				for (let col = start.col; col <= end.col; col++)
					if (characters.runFonts(sheet, row, col)) return true;
			return false;
		});
	};
	const write = (field: string, value: VbaWireValue) => {
		if (input.readOnly()) throw new VbaHostError(1004);
		if (!sheet.applyStyle) throw new VbaHostError(438);
		const update = patch(field, value);
		if (!update) return;
		const apply = () => editAreas(sheet, areas, (area) => sheet.applyStyle!(area, update));
		const { font } = update;
		const characters = input.extras?.characters;
		if (!font || !characters || !hasRuns(characters)) return apply();
		// As in Excel, the runs of a text take the change and keep their other properties.
		if (!sheet.batch) throw new VbaHostError(438);
		sheet.batch(() => {
			apply();
			characters.setRunFonts(sheet, areas, font);
		});
	};
	const object = (name: 'Font' | 'Interior') => {
		const field = (key: string) => (name === 'Interior' ? 'Fill' : key);
		const interior = name === 'Interior' ? input.extras?.interior : undefined;
		return objects.add(
			name,
			extend(
				name,
				{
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
				},
				{ sheet, areas },
			),
		);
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
