import {
	currentRegion,
	displayText,
	effectiveStyleId,
	findRangeCell,
	formulaToR1C1,
	navigate,
	rangesIntersect,
	styleAt,
	usedRange,
	type Workbook,
	type Worksheet,
} from 'ooxml-core/xlsx';
import { VbaHostError, type ExcelLinkedBook, type VbaLinkedSheetPort } from 'ooxml-core/vba/run';

/** Cells one search for a region or an edge may look at. */
const NAVIGATION_PROBES = 100_000;

/** Runs a search of the model, whose limits and refusals a macro sees as error 1004. */
function search<T>(run: () => T): T {
	try {
		return run();
	} catch {
		throw new VbaHostError(1004);
	}
}

function sheetPort(book: Workbook, sheet: Worksheet, index: number): VbaLinkedSheetPort {
	const cell = (row: number, col: number) => sheet.rows.get(row)?.get(col);
	const style = (row: number, col: number) => styleAt(book, effectiveStyleId(sheet, row, col));
	return {
		identity: sheet,
		name: sheet.name,
		...(sheet.codeName ? { codeName: sheet.codeName } : {}),
		index,
		state: sheet.state,
		protected: !!sheet.protection?.sheet,
		usedRange: () => usedRange(sheet),
		visibility: () => ({
			rowInfo: sheet.rowInfo,
			columns: sheet.columns,
			hiddenByDefault: sheet.format?.zeroHeight === true,
		}),
		currentRegion: (at) => search(() => currentRegion(sheet, at, NAVIGATION_PROBES)),
		find: (area, query, after, previous) =>
			search(() => findRangeCell(book, sheet, area, query, after, previous)),
		end: (at, key) => search(() => navigate(sheet, at, key, undefined, NAVIGATION_PROBES)),
		read: (row, col) => cell(row, col)?.value ?? null,
		text: (row, col) => displayText(book, cell(row, col)),
		formula: (row, col) => cell(row, col)?.formula,
		formulaR1C1: (row, col) => {
			const formula = cell(row, col)?.formula;
			return formula === undefined ? undefined : formulaToR1C1(formula, { row, col });
		},
		numberFormat: (row, col) => style(row, col).numFmt ?? 'General',
		cellStyle: (row, col) => ({
			style: style(row, col),
			defaultFont: styleAt(book, 0).font,
			theme: book.theme,
		}),
		richText: (row, col) => {
			const found = cell(row, col);
			if (!found || found.formula !== undefined || typeof found.value !== 'string')
				return undefined;
			return { text: found.value, runs: found.richText };
		},
		protection: (row, col, key) => style(row, col).protection?.[key] ?? key === 'locked',
		groups: (range, kind) => {
			if (kind !== 'merge') throw new VbaHostError(438);
			return sheet.merges.filter((merge) => rangesIntersect(merge, range));
		},
	};
}

/**
 * A workbook loaded for one of its macros, as `excelVbaHost` takes it: the saved values, formulas
 * and formats, never a write or a recalculation. Every read refuses once `isOpen` says that the
 * workbook was released.
 */
export function linkedWorkbook(
	book: Workbook,
	{ name, isOpen }: { readonly name: string; readonly isOpen: () => boolean },
): ExcelLinkedBook {
	const open = () => {
		if (!isOpen()) throw new VbaHostError(1004);
		return book;
	};
	const ports: VbaLinkedSheetPort[] = [];
	const carried: ReturnType<NonNullable<ExcelLinkedBook['carriedTabs']>>[number][] = [];
	book.sheets.forEach((sheet, i) => {
		if (!sheet.carriedSheet) {
			const port = sheetPort(book, sheet, i + 1);
			// A macro keeps handles of sheets, so each read checks again and not only the lookup.
			for (const [key, read] of Object.entries(port) as [string, unknown][])
				if (typeof read === 'function')
					Object.assign(port, {
						[key]: (...args: unknown[]): unknown => (open(), Reflect.apply(read, port, args)),
					});
			ports.push(port);
			return;
		}
		carried.push({
			identity: sheet,
			name: sheet.name,
			index: i + 1,
			state: sheet.state,
			codeName: sheet.codeName,
			kind: sheet.carriedKind,
		});
	});
	return {
		name: () => (open(), name),
		codeName: () => open().codeName ?? 'ThisWorkbook',
		sheets: () => (open(), ports),
		carriedTabs: () => (open(), carried),
		activeTab: () => open().activeSheet,
		activeSheet: () => ports.findIndex((port) => port.identity === book.sheets[open().activeSheet]),
		names: () => open().definedNames,
		isAddin: () => open().format === 'xlam' || (book.format === 'xls' && !!book.legacyAddin),
	};
}
