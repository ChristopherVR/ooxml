import { analyzeVisioFormula, traverse } from './formula-analyze';
import type { VisioFormulaAst } from './formula';

/**
 * Functions that answer from how the diagram is put together (containers, lists, callouts), and
 * the cell read off a sheet they return. In `CONTAINERSHEETREF(1)!User.Title` the sheet is found
 * at run time, but the cell is spelled out.
 * https://learn.microsoft.com/en-us/office/client-developer/visio/containersheetref-function
 */
const STRUCTURE_LOOKUPS = new Set([
	'CONTAINERSHEETREF',
	'CONTAINERCOUNT',
	'CONTAINERMEMBERCOUNT',
	'LISTSHEETREF',
	'LISTMEMBERCOUNT',
	'LISTORDER',
	'CALLOUTTARGETREF',
	'CALLOUTCOUNT',
	'DEPENDSON',
	'_SHEETCELL',
	'_SHEETCALL',
]);

/**
 * Whether every cell a dynamic formula reads or writes is spelled out in it, even when the sheet
 * is not: diagram lookups, `DEPENDSON(cell)` and `SETF(GetRef(cell), value)`. Formatting moves no
 * shape in or out of a container, so such a formula follows a formatted cell only when it names
 * that cell. A computed address or an unknown function says nothing about what it reads.
 */
export function spellsOutItsCells(formula: VisioFormulaAst): boolean {
	const { dynamic, dynamicCalls } = analyzeVisioFormula(formula);
	if (
		!dynamic ||
		!dynamicCalls.every((name) => STRUCTURE_LOOKUPS.has(name) || /^(SETF|GETREF)$/.test(name))
	)
		return false;
	let spelled = true;
	traverse(formula, {}, (node) => {
		if (node.kind !== 'call') return;
		const [target] = node.args;
		if (node.name === 'GETREF')
			spelled &&=
				node.args.length === 1 &&
				(target?.kind === 'reference' || (target?.kind === 'call' && target.name === '_SHEETCELL'));
		if (node.name === 'SETF') spelled &&= target?.kind === 'call' && target.name === 'GETREF';
	});
	return spelled;
}
