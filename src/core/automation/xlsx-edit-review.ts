import {
	formatAddress,
	formatRange,
	parseAddress,
	rangeContains,
	type CellRange,
} from '../xlsx/address';
import { forEachCellInRange, getCell } from '../xlsx/cells';
import { compareWorkbooks } from '../xlsx/compare/compare';
import type { CellDifference } from '../xlsx/compare/types';
import { displayText } from '../xlsx/display-text';
import type { Cell, CellValue, Workbook, Worksheet } from '../xlsx/model';
import { loadXlsx } from '../xlsx/read/load';
import { createEditProposal } from './proposal';
import { atRisk, follow, namedBy, shiftOf, type NamedCells } from './xlsx-edit-places';
import { runXlsxEdits, type XlsxEdit, type XlsxFormulaOptions } from './xlsx-edits';
import type { XlsxEditProposal } from './xlsx-proposal';
import { automationWorkbookOptions } from './xlsx-save';

/** A cell as it was before an edit: its value, formula (without `=`) and displayed text. */
export interface XlsxReviewedCell {
	address: string;
	value: CellValue;
	formula?: string;
	text: string;
}

/** What one edit of a batch meets, in the workbook as the edits before it left it. */
export interface XlsxEditStep {
	/** The sheet's name before the edit (the new sheet's for `addSheet`), if it has one. */
	sheet?: string;
	/** For `setCells`: what each cell held, in the order of the edit. */
	cells?: XlsxReviewedCell[];
	/** Filled cells the edit removes (hidden ones too), at most `XlsxEditReviewOptions.maxLost`. */
	lost: XlsxReviewedCell[];
	lostCount: number;
	/** What else goes with the edit: comments and notes, pictures and charts, and tables by name. */
	lostComments: number;
	lostDrawings: number;
	lostTables: string[];
	/** Defined names the edit leaves pointing at nothing (`#REF!`). */
	brokenNames: string[];
	/** For `setName`: the formula the name had. */
	previousFormula?: string;
	/** Where the edited cells are once every edit is applied; absent when nothing is left of them. */
	at?: { sheet: number; ranges: string[] };
}

export interface XlsxEditEffect {
	sheet: string;
	address: string;
	before: CellValue;
	after: CellValue;
}

export interface XlsxEditReviewOptions extends XlsxFormulaOptions {
	/** Lost cells listed per edit (default 20); `lostCount` counts them all. */
	maxLost?: number;
	/** Differences looked at for `effects` (default 1000). */
	maxDifferences?: number;
}

export interface XlsxEditReview {
	/** Pass it to `applyXlsxProposal` once these edits are approved. */
	proposal: XlsxEditProposal;
	/** One per edit, in order. */
	steps: XlsxEditStep[];
	/**
	 * Cells whose value changes although no edit names them (formulas that recalculate, spilled
	 * ranges). A cell that only moved with its row, column or sheet is not one.
	 */
	effects: XlsxEditEffect[];
	/** There were more differences than `maxDifferences`. */
	truncated: boolean;
	warnings: string[];
}

function reviewed(
	workbook: Workbook,
	cell: Cell | undefined,
	row: number,
	col: number,
): XlsxReviewedCell {
	return {
		address: formatAddress({ row, col }),
		value: cell?.value ?? null,
		...(cell?.formula !== undefined && { formula: cell.formula }),
		text: cell ? displayText(workbook, cell) : '',
	};
}

const isFilled = (cell: Cell) =>
	cell.formula !== undefined || (cell.value !== null && cell.value !== '');

function filledCells(workbook: Workbook, sheet: Worksheet, range: CellRange): XlsxReviewedCell[] {
	const found: { row: number; col: number; cell: Cell }[] = [];
	forEachCellInRange(sheet, range, (cell, row, col) => {
		if (isFilled(cell)) found.push({ row, col, cell });
	});
	return found
		.sort((a, b) => a.row - b.row || a.col - b.col)
		.map(({ row, col, cell }) => reviewed(workbook, cell, row, col));
}

const brokenNames = (workbook: Workbook) =>
	workbook.definedNames.filter((name) => name.formula.includes('#REF!')).map((name) => name.name);

/** Runs one edit and notes what it met and what went with it. */
function takeStep(
	workbook: Workbook,
	edit: XlsxEdit,
	apply: () => void,
	maxLost: number,
): XlsxEditStep {
	const index = 'sheet' in edit ? edit.sheet : undefined;
	const sheet = index === undefined ? undefined : workbook.sheets[index];
	const name = sheet?.name;
	const range = atRisk(edit);
	const filled = sheet && range ? filledCells(workbook, sheet, range) : [];
	const cells =
		edit.op === 'setCells' && sheet && Array.isArray(edit.cells)
			? edit.cells.map((cell) => {
					const at = parseAddress(String(cell?.address));
					return at
						? reviewed(workbook, getCell(sheet, at.row, at.col), at.row, at.col)
						: { address: String(cell?.address), value: null, text: '' };
				})
			: undefined;
	const had = sheet && {
		comments: sheet.comments.length,
		drawings: sheet.drawings.length,
		tables: sheet.tables.map((table) => table.displayName),
	};
	const broken = new Set(brokenNames(workbook));
	const defined =
		edit.op === 'setName'
			? workbook.definedNames.find(
					(item) =>
						item.name.toLowerCase() === String(edit.name).toLowerCase() &&
						item.localSheet === edit.sheet,
				)?.formula
			: undefined;
	apply();
	const left = edit.op === 'deleteSheet' ? undefined : sheet;
	// Merging keeps one value, which may move to the corner.
	const lost = edit.op === 'merge' && sheet && range ? discarded(sheet, filled) : filled;
	const shown = edit.op === 'addSheet' ? workbook.sheets[workbook.activeSheet]?.name : name;
	return {
		...(shown !== undefined && { sheet: shown }),
		...(cells && { cells }),
		lost: lost.slice(0, maxLost),
		lostCount: lost.length,
		lostComments: Math.max(0, (had?.comments ?? 0) - (left?.comments.length ?? 0)),
		lostDrawings: Math.max(0, (had?.drawings ?? 0) - (left?.drawings.length ?? 0)),
		lostTables: (had?.tables ?? []).filter(
			(table) => !left?.tables.some((item) => item.displayName === table),
		),
		brokenNames: brokenNames(workbook).filter((item) => !broken.has(item)),
		...(defined !== undefined && { previousFormula: defined }),
	};
}

/** Of the cells filled before a merge, those whose value no merged corner holds now. */
function discarded(sheet: Worksheet, filled: XlsxReviewedCell[]): XlsxReviewedCell[] {
	const kept = new Set<string>();
	return filled.filter((cell) => {
		const at = parseAddress(cell.address)!;
		const merge = sheet.merges.find((range) => rangeContains(range, at));
		if (!merge) return false;
		// Row by row, the first filled cell of each merge survives in its corner.
		const corner = formatRange(merge);
		if (kept.has(corner)) return true;
		kept.add(corner);
		return false;
	});
}

/**
 * The workbook before the edits, with only its rows, columns and sheets put where the edits put
 * them and every value as it was, so a comparison by address sees what changed, not what moved.
 */
async function alignedOriginal(bytes: Uint8Array, edits: readonly XlsxEdit[]): Promise<Workbook> {
	const before = await loadXlsx(bytes);
	const moves = edits.filter(
		(edit) => shiftOf(edit) || ['addSheet', 'renameSheet', 'deleteSheet'].includes(edit.op),
	);
	if (!moves.length) return before;
	try {
		runXlsxEdits(before, moves, {}, { recalculate: false });
		return before;
	} catch {
		// A move that only works after another edit: compare by address, which lists too much.
		return loadXlsx(bytes);
	}
}

const same = (a: CellValue, b: CellValue) => JSON.stringify(a) === JSON.stringify(b);

/**
 * Proposes `edits` like `proposeXlsxEdits`, and says for each edit what it meets where it runs:
 * what the cells held, what is lost and where it all ends up, so a person can approve it from a
 * list. Nothing is saved. To accept only some of the edits, review those again.
 */
export async function reviewXlsxEdits(
	bytes: Uint8Array,
	edits: readonly XlsxEdit[],
	options: XlsxEditReviewOptions = {},
): Promise<XlsxEditReview> {
	const after = await loadXlsx(bytes);
	const steps: XlsxEditStep[] = [];
	const named: (NamedCells | undefined)[] = [];
	runXlsxEdits(after, edits, options, {
		step(edit, index, apply) {
			steps.push(takeStep(after, edit, apply, options.maxLost ?? 20));
			for (let earlier = 0; earlier < index; earlier++)
				named[earlier] = follow(named[earlier], edit, after);
			named.push(namedBy(edit, after));
		},
	});
	await automationWorkbookOptions(after);
	const comparison = compareWorkbooks(await alignedOriginal(bytes, edits), after, {
		categories: ['enteredValue', 'formula', 'calculatedValue'],
		maxDifferences: options.maxDifferences ?? 1000,
		sheetMatch: 'sheetId',
	});
	const effects = comparison.sheets.flatMap((sheet) => {
		const own = named.filter((item) => item?.says && item.sheet === sheet.afterIndex);
		const said = ({ address, after: { value } }: CellDifference) =>
			own.some(
				(item) =>
					(item!.says === 'typed' || value === null) &&
					item!.ranges.some((range) => rangeContains(range, address)),
			);
		return sheet.cells
			.filter((cell) => !same(cell.before.value, cell.after.value) && !said(cell))
			.map((cell) => ({
				sheet: sheet.name,
				address: formatAddress(cell.address),
				before: cell.before.value,
				after: cell.after.value,
			}));
	});
	steps.forEach((step, index) => {
		const item = named[index];
		if (item?.ranges.length)
			step.at = { sheet: item.sheet, ranges: item.ranges.map((range) => formatRange(range)) };
	});
	return {
		proposal: createEditProposal('xlsx', bytes, edits),
		steps,
		effects,
		truncated: comparison.truncated,
		warnings: after.warnings,
	};
}
