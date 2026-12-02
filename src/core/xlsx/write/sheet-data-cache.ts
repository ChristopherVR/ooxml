import type { Cell, Worksheet } from '../model';
import { isPlainValueCell, sheetDataXml, type CellWriteContext } from './sheet-data';

// Only keep a serialized copy where the cell work is substantial and the extra memory bounded.
const MIN_CELLS = 2_000;
const MAX_CELLS = 100_000;

interface CachedSheetData {
	styleCount: number;
	/** Flat `[row, column, styleId, value]` tuples, in model iteration order. */
	cells: Float64Array;
	xml: string;
}

const cache = new WeakMap<Worksheet, CachedSheetData>();

/** A code for numeric, Boolean or null cells whose output uses no package-wide registries. */
function scalarCode(cell: Cell): number | undefined {
	if (!isPlainValueCell(cell)) return undefined;
	const value = cell.value;
	if (value === null) return NaN;
	if (typeof value === 'boolean') return value ? Infinity : -Infinity;
	return typeof value === 'number' && Number.isFinite(value) ? value : undefined;
}

function snapshot(sheet: Worksheet): Float64Array | undefined {
	let count = 0;
	for (const row of sheet.rows.values()) count += row.size;
	if (count < MIN_CELLS || count > MAX_CELLS) return undefined;
	const cells = new Float64Array(count * 4);
	let offset = 0;
	for (const [row, contents] of sheet.rows) {
		for (const [col, cell] of contents) {
			const code = scalarCode(cell);
			if (code === undefined) return undefined;
			cells[offset++] = row;
			cells[offset++] = col;
			cells[offset++] = cell.styleId ?? 0;
			cells[offset++] = code;
		}
	}
	return cells;
}

function matches(sheet: Worksheet, values: Float64Array): boolean {
	let offset = 0;
	for (const [row, contents] of sheet.rows) {
		for (const [col, cell] of contents) {
			if (
				values[offset++] !== row ||
				values[offset++] !== col ||
				values[offset++] !== (cell.styleId ?? 0) ||
				!Object.is(values[offset++], scalarCode(cell))
			)
				return false;
		}
	}
	return offset === values.length;
}

/** Reuses a scalar sheet's cell XML only after checking the current mutable model. */
export function reusableSheetDataXml(ctx: CellWriteContext, sheet: Worksheet): string {
	if (ctx.headerText.size || ctx.formulas?.size || sheet.rowInfo.size || sheet.dataTables?.length) {
		cache.delete(sheet);
		return sheetDataXml(ctx, sheet);
	}
	const previous = cache.get(sheet);
	if (previous?.styleCount === ctx.styleCount && matches(sheet, previous.cells))
		return previous.xml;
	const cells = snapshot(sheet);
	const xml = sheetDataXml(ctx, sheet);
	if (cells) cache.set(sheet, { styleCount: ctx.styleCount, cells, xml });
	else cache.delete(sheet);
	return xml;
}
