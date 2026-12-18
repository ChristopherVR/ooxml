import { rangeSize, type CellRange } from '../../../xlsx/address';
import type { Fill } from '../../../xlsx/model';
import { commonProperty, MAX_RANGE_ITEMS } from '../excel-values';
import type { ExcelInteriorExtras } from '../excel-extras';
import { VbaHostError } from '../host-objects';
import { officeLong } from '../office';
import type { VbaWireValue } from '../wire';
import { interiorConstants, interiorMembers, interiorWriter, readInterior } from './interior';

const longs = new Set([
	'Pattern',
	'ColorIndex',
	'PatternColorIndex',
	'ThemeColor',
	'PatternThemeColor',
]);

/** `Range.Interior` beyond `Color`: the pattern, its color and the palette, theme and tint forms. */
export const interiorExtras: ExcelInteriorExtras = {
	members: interiorMembers,
	constants: interiorConstants,
	read(sheet, field, common) {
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
	},
	write(sheet, areas, field, value: VbaWireValue) {
		if (!sheet.applyStyle || !sheet.cellStyle) throw new VbaHostError(438);
		const change = interiorWriter(field, value);
		if (areas.reduce((n, area) => n + rangeSize(area), 0) > MAX_RANGE_ITEMS)
			throw new VbaHostError(1004);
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
	},
};
