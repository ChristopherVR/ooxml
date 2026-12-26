import { fail } from './package-common';
import { replaceableCell } from './edit-geometry-admission';
import { parseVisioFormula, type VisioFormulaAst } from './formula';

function themeLiteral(node: VisioFormulaAst): boolean {
	if (node.kind === 'string' || node.kind === 'number') return true;
	// MSOTINT darkens with a negative percent.
	if (node.kind === 'unary' && node.operator === '-') return node.operand.kind === 'number';
	if (node.kind !== 'call' || !node.args.every(themeLiteral)) return false;
	// A literal colour as the fallback of a lookup: THEMEVAL("LineColor",RGB(0,0,0)).
	if (node.name === 'RGB')
		return node.args.length === 3 && node.args.every((arg) => arg.kind === 'number');
	if (node.name === 'THEMEGUARD') return node.args.length <= 1;
	// A lighter or darker Theme Colors swatch: MSOTINT(THEMEVAL("AccentColor"),80).
	if (node.name === 'MSOTINT') return node.args.length === 2;
	if (node.name === 'THEME')
		return node.args.length === 0 || (node.args.length === 1 && node.args[0]?.kind === 'string');
	if (node.name !== 'THEMEVAL' || node.args.length > 2) return false;
	const selector = node.args[0];
	return (
		!selector ||
		selector.kind === 'string' ||
		(selector.kind === 'number' &&
			selector.unit === 'scalar' &&
			Number.isInteger(selector.value) &&
			selector.value >= 1 &&
			selector.value <= 8)
	);
}
/** A literal THEMEVAL/THEME/THEMEGUARD lookup, resolved from the theme by readers. */
export function isThemeLookupFormula(source: string | undefined): boolean {
	const ast = source ? parseVisioFormula(source) : undefined;
	return (
		ast?.kind === 'call' &&
		['THEMEVAL', 'THEME', 'THEMEGUARD'].includes(ast.name) &&
		themeLiteral(ast)
	);
}

/**
 * A cell that formatting overwrites. As a move does (`replaceableCell`), the new value replaces any
 * formula the cell had, whatever it reads: `THEMEGUARD` gives way too, a `GUARD` around the whole
 * formula keeps it, and `BOUND` and `SETATREF`, which take the value instead, are refused. Recorded
 * from Visio 16 for `SetFormulas`, `CharProps`, `ParaProps` and Bold (`edit-replaced-format-formulas.test.ts`).
 */
export function assertEditableFormattingCell(cell: Element | undefined): void {
	if (cell?.hasAttribute('E'))
		fail('EDIT_PROTECTED_CELL', 'Cannot overwrite an error formatting cell.');
	replaceableCell(cell);
}
