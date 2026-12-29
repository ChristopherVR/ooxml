import { executableCellFormula } from './cell-formula';
import { analyzeVisioFormula, parseVisioFormula, type VisioFormulaReference } from './formula';
import { MAX_FORMULA } from './formula-cache';
import { canonicalCellName } from './formula-cell-names';
import type { VisioShapeSheet, VisioShapeSheetCell } from './shape-sheet';

/** What the formula of one cell reads, and which cells of the same sheet read that cell. */
export interface VisioShapeSheetTrace {
	/** Cells the formula names: `inside` when the sheet shown holds the cell. */
	precedents: { reference: string; inside: boolean }[];
	/** Cells of the sheet whose formula names the cell. */
	dependents: string[];
	/** The formula may read cells it does not name, or could not be read. */
	partial: boolean;
}

/** Characters of formulas read for one trace; a sheet that holds more is traced in part. */
const MAX_TEXT = 1 << 21;

const cellsOf = (sheet: VisioShapeSheet): VisioShapeSheetCell[] =>
	sheet.sections.flatMap((section) => [
		...section.cells,
		...section.rows.flatMap((row) => row.cells),
	]);

/** Another sheet as a formula names it, empty for a cell of the same sheet. */
function owner(reference: VisioFormulaReference): string {
	const page = reference.page === undefined ? '' : `Pages[${reference.page}]!`;
	if (reference.shapeId !== undefined) return `${page}Sheet.${reference.shapeId}!`;
	return reference.sheet === 'doc'
		? 'TheDoc!'
		: reference.sheet === 'page' && !page
			? 'ThePage!'
			: page;
}

/** The references of a formula, or undefined when it cannot be read. */
function readsOf(
	formula: string,
): { references: VisioFormulaReference[]; open: boolean } | undefined {
	const source = executableCellFormula(formula);
	if (!source) return { references: [], open: false };
	try {
		const analysis = analyzeVisioFormula(parseVisioFormula(source, { qualified: true }), {
			literalIndirect: true,
		});
		return {
			references: analysis.references.filter(
				(ref) => owner(ref) !== '' || !/^(true|false)$/i.test(ref.cell),
			),
			open: analysis.dynamic,
		};
	} catch {
		return undefined;
	}
}

/** Follow the formulas of one sheet in both directions from `reference`. */
export function traceVisioShapeSheet(
	sheet: VisioShapeSheet,
	reference: string,
): VisioShapeSheetTrace {
	const cells = cellsOf(sheet);
	const names = new Map(cells.map((cell) => [canonicalCellName(cell.reference), cell.reference]));
	const target = canonicalCellName(reference);
	const precedents = new Map<string, { reference: string; inside: boolean }>();
	const dependents: string[] = [];
	let partial = false;
	let room = MAX_TEXT;
	for (const cell of cells) {
		const own = canonicalCellName(cell.reference) === target;
		if (cell.formula.length > MAX_FORMULA || (room -= cell.formula.length) < 0) {
			partial = true;
			continue;
		}
		const read = readsOf(cell.formula);
		if (!read) {
			if (own || cell.formula.toLowerCase().includes(target)) partial = true;
			continue;
		}
		if (own) {
			partial ||= read.open;
			// The analysis lists the last reference first.
			for (const ref of [...read.references].reverse()) {
				const sheetName = owner(ref);
				const inside = sheetName ? undefined : names.get(canonicalCellName(ref.cell));
				const name = inside ?? sheetName + ref.cell;
				precedents.set(name, { reference: name, inside: inside !== undefined });
			}
		} else if (read.references.some((ref) => !owner(ref) && canonicalCellName(ref.cell) === target))
			dependents.push(cell.reference);
	}
	return { precedents: [...precedents.values()], dependents, partial };
}
