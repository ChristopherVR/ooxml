// Conditional formats and validations whose ranges a band shift (Insert cells, Delete cells) moves
// unevenly. Relative formulas are written against the top-left of the rule's bounding box, so the
// formula of each range has to be rewritten as the formula of that range's own cells (Excel's
// model, measured in `__fixtures__/excel-structural-shifts.json`): per range, as the cells move,
// then written against the new bounding box. One rule stays when every range gives the same
// formula; otherwise it splits into one rule per formula, each with its own ranges.
import { type CellAddress, type CellRange, boundingStart } from '../address';
import type { ConditionalFormat, DataValidation, Worksheet } from '../model';
import { shiftFormulaInBand } from './band-formulas';
import { crossesBand, deletedCells } from './band-guards';
import { rewriteConditionalRule } from './conditional-formulas';
import {
	type AxisShift,
	sameRange,
	shiftRangeInBand,
	splitRangeInBand,
	subtractRange,
} from './range-math';
import type { Band } from './shift-sheet';
import { moveValidationFormula } from './validation-ranges';

/** The rule copies a band shift reads its original formulas from, by the live rule. */
export interface PristineRules {
	formats: Map<ConditionalFormat, ConditionalFormat>;
	validations: Map<DataValidation, DataValidation>;
}

/** Whether a rule on these ranges is rebased per range (several ranges, or one the band cuts). */
export function needsPerRange(ranges: CellRange[], shift: AxisShift, band: Band): boolean {
	return ranges.length > 1 || ranges.some(crossesBand(shift, band));
}

/** Copies the rules `needsPerRange` covers, before the workbook-wide formula rewrite changes them. */
export function capturePristine(sheet: Worksheet, shift: AxisShift, band: Band): PristineRules {
	const copy = <T extends { ranges: CellRange[] }>(rules: T[]): Map<T, T> =>
		new Map(
			rules.filter((r) => needsPerRange(r.ranges, shift, band)).map((r) => [r, structuredClone(r)]),
		);
	return { formats: copy(sheet.conditionalFormats), validations: copy(sheet.dataValidations) };
}

/** How a kind of rule exposes its formulas. */
interface RuleKind<T> {
	rewrite(rule: T, fn: (formula: string) => string): void;
}

const formatKind: RuleKind<ConditionalFormat> = {
	rewrite: (format, fn) => {
		for (const rule of format.rules) rewriteConditionalRule(rule, fn);
	},
};

const validationKind: RuleKind<DataValidation> = {
	rewrite: (rule, fn) => {
		for (const key of ['formula1', 'formula2'] as const)
			if (rule[key] !== undefined) rule[key] = fn(rule[key]);
	},
};

/**
 * Whether Excel lists this range after the others once the shift has cut it: a range the shift
 * splits along its axis, or a delete that removes the cells its range starts with.
 */
function listedLast(r: CellRange, shift: AxisShift, band: Band): boolean {
	const other = shift.axis === 'row' ? 'col' : 'row';
	if (r.end[other] < band.lo || r.start[other] > band.hi) return false;
	const first = r.start[shift.axis];
	if (first < shift.at) return r.end[shift.axis] >= shift.at;
	return (
		shift.count < 0 && first < shift.at - shift.count && r.end[shift.axis] >= shift.at - shift.count
	);
}

/** Row and column far enough from the origin that no relative offset leaves the sheet. */
const BASE = { row: 5000, col: 200 };

function splitRule<T extends { ranges: CellRange[] }>(
	rule: T,
	kind: RuleKind<T>,
	sheet: string,
	shift: AxisShift,
	band: Band,
): T[] {
	const anchor = boundingStart(rule.ranges);
	if (!anchor) return [rule];
	const removed = shift.count < 0 ? deletedCells(shift, band) : undefined;
	const order = rule.ranges.map((_, i) => i);
	const last = order.filter((i) => listedLast(rule.ranges[i]!, shift, band));
	const sequence = [...order.filter((i) => !last.includes(i)), ...last];
	const groups: { key: string; ranges: CellRange[]; proto: T; at: CellAddress; moved: boolean }[] =
		[];
	for (const i of sequence) {
		const range = rule.ranges[i]!;
		const pieces = splitRangeInBand(range, shift, band.lo, band.hi);
		if (!pieces.length) continue;
		// The cell the formula is taken to live in: the range's first cell the shift leaves.
		const from = boundingStart(removed ? subtractRange(range, removed) : [range]) ?? range.start;
		const to = shiftRangeInBand({ start: from, end: from }, shift, band.lo, band.hi)?.start ?? from;
		const proto = structuredClone(rule);
		const seen: string[] = [];
		kind.rewrite(proto, (formula) => {
			const moved = moveValidationFormula(formula, from.row - anchor.row, from.col - anchor.col);
			const next = shiftFormulaInBand(moved, sheet, sheet, shift, band);
			seen.push(moveValidationFormula(next, BASE.row - to.row, BASE.col - to.col));
			return next;
		});
		const key = seen.join('\u0000');
		const group = groups.find((g) => g.key === key);
		const moved = pieces.length !== 1 || !sameRange(pieces[0]!, range);
		if (group) {
			group.ranges.push(...pieces);
			group.moved ||= moved;
		} else groups.push({ key, ranges: [...pieces], proto, at: to, moved });
	}
	// Rules whose ranges the shift moved follow the ones it left where they were.
	groups.sort((a, b) => Number(a.moved) - Number(b.moved));
	return groups.map(({ ranges, proto, at }) => {
		const start = boundingStart(ranges) ?? at;
		kind.rewrite(proto, (f) => moveValidationFormula(f, start.row - at.row, start.col - at.col));
		return Object.assign(proto, { ranges });
	});
}

/** The rules a conditional format becomes when a band shift moves its ranges unevenly. */
export function splitFormatInBand(
	format: ConditionalFormat,
	sheet: string,
	shift: AxisShift,
	band: Band,
): ConditionalFormat[] {
	return splitRule(format, formatKind, sheet, shift, band);
}

/** The rules a validation becomes when a band shift moves its ranges unevenly. */
export function splitValidationInBand(
	rule: DataValidation,
	sheet: string,
	shift: AxisShift,
	band: Band,
): DataValidation[] {
	return splitRule(rule, validationKind, sheet, shift, band);
}

/**
 * Excel numbers the rules a split makes one after another and moves the rules below them down:
 * the copies get the source's priorities offset by their position, and the returned bump says
 * which priorities above `above` the other rules must move by.
 */
export function numberSplitPriorities(
	copies: ConditionalFormat[],
): { above: number; by: number } | undefined {
	if (copies.length < 2) return undefined;
	const priorities = copies[0]!.rules.map((r) => r.priority);
	const above = Math.max(...priorities);
	const span = above - Math.min(...priorities) + 1;
	copies.forEach((format, g) => {
		for (const rule of format.rules) rule.priority += g * span;
	});
	return { above, by: (copies.length - 1) * span };
}
