import { analyzeVisioFormula, traverse } from './formula-analyze';
import type { VisioFormulaAst } from './formula';

/**
 * Functions that answer from how the diagram is put together (containers, lists, callouts), the
 * cell read off a sheet they return, and calls that name the cells they follow or write. In `CONTAINERSHEETREF(1)!User.Title` the sheet is found
 * at run time, but the cell is spelled out.
 * https://learn.microsoft.com/en-us/office/client-developer/visio/containersheetref-function
 */
export const SPELLED =
	/^(CONTAINER(SHEETREF|(MEMBER)?COUNT)|LIST(SHEETREF|MEMBERCOUNT|ORDER)|CALLOUT(TARGETREF|COUNT)|DEPENDSON|_SHEETC(E|A)LL|SETF|GETREF|SETATREF(EXPR|EVAL)?)$/;

/**
 * A cell name as XML section and row names spell it: native ShapeSheet names differ for text cells.
 * https://learn.microsoft.com/en-us/office/client-developer/visio/style-cell-character-section
 */
export const canonicalCell = (name: string): string =>
	name
		.toLowerCase()
		.replace(/^char\.([a-z]+)$/, 'character.0.$1')
		.replace(/^para\.([a-z]+)$/, 'paragraph.0.$1');

/** The names in the text of a formula: cells, functions and units. */
export const formulaNames = (source: string): string[] =>
	source.match(/[A-Za-z_][A-Za-z_0-9.]*/g) ?? [];

/** Whether the text of a formula names one of `cells` (canonical names), on whatever sheet. */
export const namesCell = (source: string, cells: ReadonlySet<string>): boolean =>
	formulaNames(source).some((token) => cells.has(canonicalCell(token)));

/**
 * Whether the only dynamic calls of a formula are redirects to cells it spells out. `SETATREF(cell)`
 * reads the cell it names, on the sheet it names, so the references of such a formula say it all: the
 * same formula on a copy of the shape is about the copy.
 */
export const redirectsToItsCells = (formula: VisioFormulaAst): boolean =>
	analyzeVisioFormula(formula).dynamicCalls.every((call) => /^SETATREF(EXPR|EVAL)?$/.test(call)) &&
	spellsOutItsCells(formula);

/**
 * Whether every cell a dynamic formula reads or writes is spelled out in it, even when the sheet
 * is not: diagram lookups, `DEPENDSON(cell)`, `SETATREF(cell)` and
 * `SETF(GetRef(cell), value)`. Formatting moves no
 * shape in or out of a container, so such a formula follows a formatted cell only when it names
 * that cell. A computed address or an unknown function says nothing about what it reads.
 */
export function spellsOutItsCells(formula: VisioFormulaAst): boolean {
	const { dynamic, dynamicCalls } = analyzeVisioFormula(formula);
	let spelled = dynamic && dynamicCalls.every((name) => SPELLED.test(name));
	traverse(formula, {}, (node) => {
		if (node.kind !== 'call') return;
		const target = node.args[0] as { kind?: string; name?: string } | undefined;
		if (node.name === 'SETATREF') spelled &&= target?.kind === 'reference';
		if (node.name === 'SETF') spelled &&= target?.name === 'GETREF';
		if (node.name === 'GETREF')
			spelled &&=
				node.args.length === 1 && (target?.kind === 'reference' || target?.name === '_SHEETCELL');
	});
	return spelled;
}
