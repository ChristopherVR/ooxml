// Relative formulas of conditional formats and validations are written against the top-left of
// their ranges' bounding box (Excel's rule, measured). The workbook-wide rewrite has already moved
// their references as formulas of that cell; when the band shift moves the cell (or the box's
// top-left changes because the ranges split or shift unevenly) the formula moves with the cell
// from where it ended up to the new top-left, which is what Excel stores.
import { type CellRange, boundingStart } from '../address';
import type { ConditionalFormat, DataValidation } from '../model';
import { rewriteConditionalRule } from './conditional-formulas';
import { type AxisShift, shiftRangeInBand } from './range-math';
import type { Band } from './shift-sheet';
import { moveValidationFormula } from './validation-ranges';

type Rewrite = (formula: string) => string;

/** The formula rewrite for a rule whose ranges become `next`, or undefined when none is needed. */
function anchorRewrite(
	old: CellRange[],
	next: CellRange[],
	shift: AxisShift,
	band: Band,
): Rewrite | undefined {
	const from = boundingStart(old);
	const to = boundingStart(next);
	if (!from || !to) return undefined;
	// Where the old anchor cell went (a deleted anchor counts as unmoved).
	const moved =
		shiftRangeInBand({ start: from, end: from }, shift, band.lo, band.hi)?.start ?? from;
	const dRow = to.row - moved.row;
	const dCol = to.col - moved.col;
	if (!dRow && !dCol) return undefined;
	return (formula) => moveValidationFormula(formula, dRow, dCol);
}

export function rebaseFormatInBand(
	format: ConditionalFormat,
	ranges: CellRange[],
	shift: AxisShift,
	band: Band,
): ConditionalFormat {
	const rewrite = anchorRewrite(format.ranges, ranges, shift, band);
	if (!rewrite) return { ...format, ranges };
	const next = { ...structuredClone(format), ranges };
	for (const rule of next.rules) rewriteConditionalRule(rule, rewrite);
	return next;
}

export function rebaseValidationInBand(
	rule: DataValidation,
	ranges: CellRange[],
	shift: AxisShift,
	band: Band,
): DataValidation {
	const rewrite = anchorRewrite(rule.ranges, ranges, shift, band);
	const next = { ...structuredClone(rule), ranges };
	if (!rewrite) return next;
	for (const key of ['formula1', 'formula2'] as const)
		if (next[key] !== undefined) next[key] = rewrite(next[key]);
	return next;
}
