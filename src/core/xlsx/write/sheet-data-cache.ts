import type { Cell, Worksheet } from '../model';
import { isPlainValueCell, sheetDataXml, type CellWriteContext } from './sheet-data';

// Only keep a serialized copy where the cell work is substantial and the extra memory bounded.
const MIN_CELLS = 2_000;
const MAX_CELLS = 100_000;
/** Longer text is truncated by the cell writer; it takes the general path. */
const MAX_PLAIN_TEXT = 32_767;

/** Fields per cell in {@link CachedSheetData.cells}. */
const STRIDE = 5;
const KIND_SCALAR = 0;
const KIND_TEXT = 1;

interface CachedSheetData {
	styleCount: number;
	/** Flat `[row, column, styleId, kind, code]` tuples, in model iteration order. */
	cells: Float64Array;
	/** The text of each string cell, in model iteration order (the `code` of a text tuple is its index). */
	texts: string[];
	/** Distinct texts in first-use order, with the shared string id each had when `xml` was built. */
	unique: string[];
	ids: number[];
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

/** The text of a plain string cell: the one case that writes a shared string id. */
function plainText(cell: Cell): string | undefined {
	return typeof cell.value === 'string' &&
		cell.value.length <= MAX_PLAIN_TEXT &&
		isPlainValueCell(cell) &&
		cell.richText === undefined &&
		cell.phonetic === undefined
		? cell.value
		: undefined;
}

function snapshot(sheet: Worksheet): Pick<CachedSheetData, 'cells' | 'texts'> | undefined {
	let count = 0;
	for (const row of sheet.rows.values()) count += row.size;
	if (count < MIN_CELLS || count > MAX_CELLS) return undefined;
	const cells = new Float64Array(count * STRIDE);
	const texts: string[] = [];
	let offset = 0;
	for (const [row, contents] of sheet.rows) {
		for (const [col, cell] of contents) {
			cells[offset++] = row;
			cells[offset++] = col;
			cells[offset++] = cell.styleId ?? 0;
			const text = plainText(cell);
			if (text !== undefined) {
				cells[offset++] = KIND_TEXT;
				cells[offset++] = texts.length;
				texts.push(text);
				continue;
			}
			const code = scalarCode(cell);
			if (code === undefined) return undefined;
			cells[offset++] = KIND_SCALAR;
			cells[offset++] = code;
		}
	}
	return { cells, texts };
}

function matches(sheet: Worksheet, previous: CachedSheetData): boolean {
	const { cells: values, texts } = previous;
	let offset = 0;
	let textIndex = 0;
	for (const [row, contents] of sheet.rows) {
		for (const [col, cell] of contents) {
			if (
				values[offset++] !== row ||
				values[offset++] !== col ||
				values[offset++] !== (cell.styleId ?? 0)
			)
				return false;
			const kind = values[offset++];
			if (kind === KIND_TEXT) {
				if (values[offset++] !== textIndex || texts[textIndex++] !== plainText(cell)) return false;
			} else if (!Object.is(values[offset++], scalarCode(cell))) return false;
		}
	}
	return offset === values.length;
}

/** Interns the cached texts as a fresh write would; false (nothing counted) when any id moved. */
function replayStrings(ctx: CellWriteContext, previous: CachedSheetData): boolean {
	const references = ctx.strings.referenceCount;
	for (let i = 0; i < previous.unique.length; i++) {
		if (ctx.strings.id(previous.unique[i]!) !== previous.ids[i]) {
			ctx.strings.referenceCount = references;
			return false;
		}
	}
	ctx.strings.referenceCount = references + previous.texts.length;
	return true;
}

/** Reuses a plain sheet's cell XML only after checking the current mutable model. */
export function reusableSheetDataXml(ctx: CellWriteContext, sheet: Worksheet): string {
	if (ctx.headerText.size || ctx.formulas?.size || sheet.rowInfo.size || sheet.dataTables?.length) {
		cache.delete(sheet);
		return sheetDataXml(ctx, sheet);
	}
	const previous = cache.get(sheet);
	if (previous?.styleCount === ctx.styleCount && matches(sheet, previous)) {
		// The XML holds shared string ids, which are only valid when the table assigns the same ones.
		if (replayStrings(ctx, previous)) return previous.xml;
	}
	const captured = snapshot(sheet);
	const referencesBefore = ctx.strings.referenceCount;
	const xml = sheetDataXml(ctx, sheet);
	if (!captured) {
		cache.delete(sheet);
		return xml;
	}
	// Re-intern each distinct text (already in the table) to record the id this write assigned.
	const unique: string[] = [];
	const ids: number[] = [];
	const seen = new Set<string>();
	for (const text of captured.texts) {
		if (seen.has(text)) continue;
		seen.add(text);
		unique.push(text);
		ids.push(ctx.strings.id(text));
	}
	ctx.strings.referenceCount = referencesBefore + captured.texts.length;
	cache.set(sheet, { styleCount: ctx.styleCount, ...captured, unique, ids, xml });
	return xml;
}
