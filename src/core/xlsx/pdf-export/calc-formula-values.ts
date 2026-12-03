import { cellKey, type CellRange } from '../address';
import { forEachCell } from '../cells';
import { FormulaError } from '../formula/ast';
import { createCalcEngine, type CellPosition } from '../formula/engine';
import { isSpilledCell } from '../formula/spill';
import { tokenize } from '../formula/tokenizer';
import { MergeSweep } from '../layout/merge-sweep';
import { cellError, type Cell, type CellError, type Workbook, type Worksheet } from '../model';
import { calcFormulaCaption } from './calc-formula-caption';

const UNKNOWN_OPERATOR = cellError('#NAME?');
// The formula engine propagates this value through dependencies. Identity separates the
// Calc error caption from ordinary #VALUE! cells in the print workbook.
export const CALC_MISSING_OPERATOR = cellError('#VALUE!');

const REFERENCE_FUNCTIONS = new Set([
	'COUNT',
	'TYPE',
	'ISREF',
	'ISFORMULA',
	'ISNUMBER',
	'ISTEXT',
	'ISERROR',
	'ISBLANK',
]);

function importedOperatorError(cell: Cell): CellError | undefined {
	const formula = cell.formula;
	if (!formula || !/[@#]|ANCHORARRAY|SINGLE/iu.test(formula)) return;
	try {
		const tokens = tokenize(formula);
		const spill = tokens.some(
			(token) => token.spill || (token.kind === 'func' && /^ANCHORARRAY$/iu.test(token.text)),
		);
		if (spill) {
			const first = tokens.find((token) => token.kind !== 'ws');
			return first?.kind === 'func' && REFERENCE_FUNCTIONS.has(first.text.toUpperCase())
				? CALC_MISSING_OPERATOR
				: UNKNOWN_OPERATOR;
		}
		if (
			(cell.arrayRange || cell.dynamicArray) &&
			tokens.some(
				(token) =>
					(token.kind === 'op' && token.text === '@') ||
					(token.kind === 'func' && /^SINGLE$/iu.test(token.text)),
			)
		)
			return UNKNOWN_OPERATOR;
	} catch (error) {
		if (!(error instanceof FormulaError)) throw error;
	}
	return undefined;
}

function sheetOperatorErrors(sheet: Worksheet) {
	const values = new Map<number, CellError>();
	const missing: CellRange[] = [];
	const unknown: CellRange[] = [];
	forEachCell(sheet, (cell, row, col) => {
		const error = importedOperatorError(cell);
		if (!error) return;
		values.set(cellKey(row, col), error);
		if (cell.arrayRange)
			(error === CALC_MISSING_OPERATOR ? missing : unknown).push(cell.arrayRange);
	});
	return { values, missing, unknown };
}

function projectSheet(
	workbook: Workbook,
	sheet: Worksheet,
	index: number,
	errors: ReturnType<typeof sheetOperatorErrors>,
	changed: CellPosition[],
): Worksheet {
	const spills = new Map<number, CellRange>();
	forEachCell(sheet, (cell, row, col) => {
		if (!isSpilledCell(cell)) return;
		const { spillAnchor } = cell;
		const key = cellKey(spillAnchor.row, spillAnchor.col);
		const range = spills.get(key) ?? { start: { ...spillAnchor }, end: { ...spillAnchor } };
		range.end.row = Math.max(range.end.row, row);
		range.end.col = Math.max(range.end.col, col);
		spills.set(key, range);
	});
	const missing = new MergeSweep(errors.missing);
	const unknown = new MergeSweep(errors.unknown);
	const rows: Worksheet['rows'] = new Map();
	for (const [row, cells] of [...sheet.rows].sort(([a], [b]) => a - b)) {
		missing.moveTo(row);
		unknown.moveTo(row);
		const next = new Map<number, Cell>();
		for (const [col, cell] of cells) {
			const key = cellKey(row, col);
			const copy = { ...cell };
			const anchor = isSpilledCell(copy) ? copy.spillAnchor : undefined;
			const caption = !sheet.view.showFormulas
				? calcFormulaCaption(workbook, sheet, row, col)
				: undefined;
			const error =
				errors.values.get(key) ??
				(anchor ? errors.values.get(cellKey(anchor.row, anchor.col)) : undefined) ??
				(missing.at(col).merged
					? CALC_MISSING_OPERATOR
					: unknown.at(col).merged
						? UNKNOWN_OPERATOR
						: undefined);
			if (isSpilledCell(copy)) Reflect.deleteProperty(copy, 'spillAnchor');
			const imported = error ?? caption;
			if (imported !== undefined) {
				copy.value = imported;
				delete copy.formula;
				delete copy.arrayRange;
				changed.push({ sheet: index, row, col });
			} else if (copy.formula !== undefined) {
				if (copy.dynamicArray)
					copy.arrayRange ??= spills.get(key) ?? { start: { row, col }, end: { row, col } };
				else if (!copy.arrayRange) copy.legacyFormula = true;
			}
			delete copy.dynamicArray;
			next.set(col, copy);
		}
		rows.set(row, next);
	}
	return { ...sheet, rows };
}

/** Recalculate dependents of operators Calc cannot import, using a private print workbook. */
export function calcOperatorValues(workbook: Workbook, date: Date): Workbook {
	const errors = workbook.sheets.map(sheetOperatorErrors);
	if (errors.every(({ values }) => !values.size)) return workbook;
	const changed: CellPosition[] = [];
	const print = {
		...workbook,
		sheets: workbook.sheets.map((sheet, i) =>
			projectSheet(workbook, sheet, i, errors[i]!, changed),
		),
		warnings: [...workbook.warnings],
		fullCalcOnLoad: false,
	};
	const engine = createCalcEngine(print, { now: () => date });
	engine.recalculateFrom(changed);
	return engine.stopped ? workbook : print;
}
