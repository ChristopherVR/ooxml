// Update Values: the cell ranges the workbook's formulas and names ask of one linked workbook, and
// the values read for them from the linked workbook's bytes (supplied by the host's file provider).
import { parseRange, type CellRange } from '../address';
import { getCell } from '../cells';
import { sheetByName } from '../workbook';
import type { CellValue, ExternalLink, ExternalSheetCache, Workbook } from '../model';
import { loadWorkbook } from '../load/detect';
import { externalLinksOf } from './external-read';
import { requestsOf } from './external-refs';

/** Bounds for one update: ranges asked, cells copied and sheets named. */
export const MAX_LINK_RANGES = 20_000;
export const MAX_UPDATE_CELLS = 250_000;
export const MAX_UPDATE_SHEETS = 512;

/** The ranges asked of one sheet of a linked workbook. */
export interface SheetRequest {
	sheet: string;
	ranges: CellRange[];
}

/** Every range the workbook reads from link `book` (one based), grouped by sheet name. */
export function collectLinkRequests(workbook: Workbook, book: number): SheetRequest[] {
	const sheets = new Map<string, SheetRequest>();
	let count = 0;
	const add = (formula: string): void => {
		for (const request of requestsOf(formula)) {
			if (request.book !== book || count >= MAX_LINK_RANGES) continue;
			const range = parseRange(request.ref.replace(/\$/g, ''));
			if (!range) continue;
			const key = request.sheet.toLowerCase();
			let entry = sheets.get(key);
			if (!entry && sheets.size < MAX_UPDATE_SHEETS)
				sheets.set(key, (entry = { sheet: request.sheet, ranges: [] }));
			entry?.ranges.push(range);
			count++;
		}
	};
	for (const sheet of workbook.sheets)
		for (const row of sheet.rows.values())
			for (const cell of row.values()) if (cell.formula) add(cell.formula);
	for (const name of workbook.definedNames) add(name.formula);
	return [...sheets.values()];
}

/** The values of `requests` read from `linked`, aligned to the sheet names of `link`. */
export function cacheFromWorkbook(
	link: ExternalLink,
	linked: Workbook,
	requests: readonly SheetRequest[],
): { sheetNames: string[]; sheets: ExternalSheetCache[] } {
	const sheetNames = [...link.sheetNames];
	for (const request of requests)
		if (
			!sheetNames.some((n) => n.toLowerCase() === request.sheet.toLowerCase()) &&
			sheetNames.length < MAX_UPDATE_SHEETS
		)
			sheetNames.push(request.sheet);
	let budget = MAX_UPDATE_CELLS;
	const sheets = sheetNames.map((name): ExternalSheetCache => {
		const request = requests.find((r) => r.sheet.toLowerCase() === name.toLowerCase());
		const source = sheetByName(linked, name);
		const cells = new Map<string, CellValue>();
		if (!request) return { cells };
		if (!source) return { refreshError: true, cells };
		for (const range of request.ranges) {
			for (const [row, rowCells] of source.rows) {
				if (row < range.start.row || row > range.end.row) continue;
				for (const col of rowCells.keys()) {
					if (col < range.start.col || col > range.end.col || budget <= 0) continue;
					const value = getCell(source, row, col)?.value;
					if (value === null || value === undefined) continue;
					cells.set(`${row}:${col}`, value);
					budget--;
				}
			}
		}
		return { cells };
	});
	return { sheetNames, sheets };
}

/**
 * Reads the values the workbook needs from a linked workbook's bytes. The bytes come from the
 * host's file provider; nothing is fetched here. Throws when they are not a workbook.
 */
export async function readLinkedValues(
	workbook: Workbook,
	index: number,
	bytes: Uint8Array,
	fileName?: string,
): Promise<{ sheetNames: string[]; sheets: ExternalSheetCache[] }> {
	const link = externalLinksOf(workbook)[index];
	if (!link) throw new RangeError(`No link at index ${index}`);
	const linked = await loadWorkbook(bytes, fileName === undefined ? {} : { fileName });
	return cacheFromWorkbook(link, linked, collectLinkRequests(workbook, index + 1));
}
