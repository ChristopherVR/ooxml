import type { CellAddress } from '../address';
import { readR1C1Reference } from '../address-r1c1';
import type { Workbook } from '../model';
import type { RefCorner, RefSpec } from './ast';
import { boundary, fieldAt, readReference } from './lexemes';
import { rewriteRef, safeTokens } from './ref-text';

const axisText = (axis: 'R' | 'C', at: number, base: number, absolute: boolean): string => {
	if (absolute) return axis + (at + 1);
	return at === base ? axis : `${axis}[${at - base}]`;
};

/** Formats a reference relative to the cell that owns the formula. */
export function formatR1C1Ref(spec: RefSpec, base: CellAddress): string {
	const cornerText = (corner: RefCorner) =>
		(spec.kind === 'cols' ? '' : axisText('R', corner.row, base.row, corner.rowAbs)) +
		(spec.kind === 'rows' ? '' : axisText('C', corner.col, base.col, corner.colAbs));
	const start = cornerText(spec.start);
	if (spec.kind === 'cell') return start;
	const end = cornerText(spec.end);
	if ((spec.kind === 'cols' || spec.kind === 'rows') && start === end) return start;
	return `${start}:${end}`;
}

export function r1c1Reader(base: CellAddress): typeof readReference {
	// Accept pasted A1 references wherever they do not also spell an R1C1 reference.
	return (source, at, allowField) =>
		readR1C1Reference(
			source,
			at,
			base,
			(text, end) => boundary(text, end) || (!!allowField && fieldAt(text, end)),
		) ?? readReference(source, at, allowField);
}

/** Displays an A1 formula in R1C1, keeping other tokens and their original spacing. */
export function formulaToR1C1(formula: string, base: CellAddress): string {
	const tokens = safeTokens(formula);
	return (
		tokens
			?.map((token) =>
				token.ref
					? (token.prefix?.text ?? '') + formatR1C1Ref(token.ref, base) + (token.spill ? '#' : '')
					: token.text,
			)
			.join('') ?? formula
	);
}

/** Converts an R1C1 formula to the A1 text used by the calculation engine and SpreadsheetML. */
export function formulaFromR1C1(formula: string, base: CellAddress): string {
	const tokens = safeTokens(formula, r1c1Reader(base));
	return (
		tokens?.map((token) => (token.ref ? rewriteRef(token, token.ref) : token.text)).join('') ??
		formula
	);
}

export function displayFormula(
	workbook: Workbook,
	formula: string,
	row: number,
	col: number,
): string {
	return `=${workbook.refMode === 'R1C1' ? formulaToR1C1(formula, { row, col }) : formula}`;
}
