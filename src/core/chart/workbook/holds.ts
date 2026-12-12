/**
 * Whether an embedded workbook already holds what a chart write would leave in it, so a caller can
 * skip a write that changes nothing: a state undo brings back still reads the cells it was saved
 * over. Only the cells the worksheet has are read, so a range over a whole column costs what its
 * data does.
 *
 * @module chart/workbook/holds
 */
import type JSZip from 'jszip';
import { parseXml, type XmlDocument } from '../../xml/index';
import {
	parseCellAddress,
	parseChartFormulaRange,
	type CellAddress,
	type ChartFormulaRange,
} from './cellref';
import { childrenNamed, worksheetData } from './sheet-cells';
import { cellText, sharedStringTexts } from './tables';
import { validateAtomicChartWorkbookWrites } from './validation';
import type { ChartWorkbookWrite } from './writer';

/** The position of `at` in `range`, a single row or column, or -1 when it lies outside it. */
function rangeIndex(range: ChartFormulaRange, at: CellAddress): number {
	const { start, end } = range;
	if (start.col === end.col && at.col === start.col) return at.row - start.row;
	if (start.row === end.row && at.row === start.row) return at.col - start.col;
	return -1;
}

async function worksheetOf(
	zip: JSZip,
	paths: ReadonlyMap<string, string>,
	range: ChartFormulaRange,
): Promise<XmlDocument | undefined> {
	const path = paths.get(range.sheetName.toLowerCase());
	const xml = path && (await zip.file(path)?.async('string'));
	return xml ? parseXml(xml, { label: 'Worksheet' }) : undefined;
}

/**
 * The cells that leave `write`'s range holding nothing but its points: the cells it lists and an
 * empty one for every other cell of the range the worksheet has. `undefined` when the range or its
 * worksheet cannot be read.
 */
export async function chartRangeOnlyCells(
	zip: JSZip,
	paths: ReadonlyMap<string, string>,
	write: ChartWorkbookWrite,
): Promise<ChartWorkbookWrite['cells'] | undefined> {
	const cells = write.cells.map(({ index, value }) => ({ index, value }));
	const range = parseChartFormulaRange(write.formula);
	const doc = range && (await worksheetOf(zip, paths, range));
	if (!range || !doc) return undefined;
	const listed = new Set(cells.map(({ index }) => index));
	for (const row of childrenNamed(worksheetData(doc), 'row'))
		for (const cell of childrenNamed(row, 'c')) {
			const at = parseCellAddress(cell.getAttribute('r') ?? '');
			const index = at ? rangeIndex(range, at) : -1;
			if (index < 0 || index >= write.cellCount || listed.has(index)) continue;
			listed.add(index);
			cells.push({ index, value: '' });
		}
	return cells;
}

/** The most cells of a range read to match a cache that skips hidden or filtered rows. */
const MAX_FILTERED_RANGE_CELLS = 65_536;

/**
 * Whether the cells of a range that names more cells than `write` caches show its points in order
 * with only some cells skipped, as a chart over hidden or filtered rows caches the visible ones.
 */
async function holdsFiltered(
	zip: JSZip,
	paths: ReadonlyMap<string, string>,
	write: ChartWorkbookWrite,
	range: ChartFormulaRange,
): Promise<boolean> {
	const { start, end } = range;
	const size =
		start.col === end.col
			? end.row - start.row + 1
			: start.row === end.row
				? end.col - start.col + 1
				: 0;
	if (size <= write.cellCount || size > MAX_FILTERED_RANGE_CELLS) return false;
	const doc = await worksheetOf(zip, paths, range);
	if (!doc) return false;
	const shared = await sharedStringTexts(zip);
	// The range's cell texts in order; a cell the worksheet lacks is empty.
	const texts = new Array<string>(size).fill('');
	for (const row of childrenNamed(worksheetData(doc), 'row'))
		for (const cell of childrenNamed(row, 'c')) {
			const at = parseCellAddress(cell.getAttribute('r') ?? '');
			const index = at ? rangeIndex(range, at) : -1;
			if (index >= 0 && index < size) texts[index] = cellText(cell, shared);
		}
	const listed = new Map(write.cells.map(({ index, value }) => [index, value]));
	const same = (point: string, text: string) =>
		point === text ||
		(write.isNumeric &&
			point.trim() !== '' &&
			text.trim() !== '' &&
			Number(point) === Number(text));
	let at = 0;
	for (let index = 0; index < write.cellCount; index++) {
		const point = listed.get(index) ?? '';
		while (at < size && !same(point, texts[at]!)) at += 1;
		if (at >= size) return false;
		at += 1;
	}
	return true;
}

/**
 * Whether the workbook already holds what `write` leaves: every listed cell holds its value and,
 * for a range the chart did not read before (`only`), every other cell of the range is empty. Such
 * a range naming more cells than the write caches holds it when its cells show every point in
 * order (hidden or filtered rows). A write that cannot be checked is not held.
 */
export async function chartWorkbookHolds(
	zip: JSZip,
	paths: ReadonlyMap<string, string>,
	write: ChartWorkbookWrite,
): Promise<boolean> {
	try {
		const range = parseChartFormulaRange(write.formula);
		if (write.only && range && (await holdsFiltered(zip, paths, write, range))) return true;
		const cells = write.only
			? await chartRangeOnlyCells(zip, paths, write)
			: write.cells.map(({ index, value }) => ({ index, value }));
		if (!cells) return false;
		const { formula, isNumeric, cellCount } = write;
		await validateAtomicChartWorkbookWrites(
			zip,
			paths,
			[{ formula, isNumeric, cellCount, cells }],
			true,
			true,
		);
		return true;
	} catch {
		return false;
	}
}
