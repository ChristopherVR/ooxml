import { literal, redirectCalls, replaceFirstArgument } from './edit-formula-text';
import {
	effectiveFormula,
	effectiveNode,
	type InstanceCell,
	type InstanceSheet,
} from './edit-instance-sheet';
import {
	evaluateVisioFormula,
	parseVisioFormula,
	visioFormulaCachedValue,
	VisioFormulaError,
	type VisioFormulaAst,
	type VisioFormulaUnit,
} from './formula';
import { fail } from './package-common';
import { attribute } from './sheet';

// How a stencil shape takes a new value into a formula of its own or of its master, as an ordinary
// shape does (`edit-formula-writer.ts`): BOUND becomes a local formula with the value as its first
// argument, and SETATREF makes the cell it names local and stays inherited. Recorded from Visio 16
// in `__fixtures__/redirected-values-native.json`.

/** One cell of the stencil shape that is written, and the value it then has. */
export interface InstanceFormulaWrite {
	readonly cell: InstanceCell;
	readonly value: number;
	/** `Inh` where the formula stays with the master; absent for a plain value. */
	readonly formula?: string;
}
const MAX_REDIRECTS = 8;
const refuse = (what: string, why: string): never =>
	fail('EDIT_PROTECTED_CELL', `${what} is set by a formula that ${why}.`);

/**
 * The writes that give `cell` the value `asked`, the one of the cell itself first, or undefined when
 * its formula goes with the edit (`assertOverridable` says whether it may).
 */
export function instanceFormulaWrites(
	sheet: InstanceSheet,
	cell: InstanceCell | undefined,
	asked: number,
	unit: VisioFormulaUnit,
	what: string,
	depth = 0,
): InstanceFormulaWrite[] | undefined {
	const source = cell && effectiveFormula(cell);
	if (!cell || !source || !/\b(BOUND|SETATREF)\s*\(/i.test(source)) return;
	const ast = parseVisioFormula(source, { qualified: true });
	if (ast.kind === 'call' && ast.name === 'GUARD') return;
	const given = { value: asked, unit };
	if (ast.kind === 'call' && ast.name === 'BOUND') {
		const limits = ast.args.slice(1);
		const read = (node: VisioFormulaAst) => {
			try {
				return evaluateVisioFormula(node, (reference) => {
					const name = reference.cell.toLowerCase();
					if (name === 'true' || name === 'false')
						return { value: Number(name === 'true'), unit: 'scalar' };
					const own =
						reference.shapeId === undefined && !reference.sheet && reference.page === undefined
							? sheet.byName.get(name)
							: undefined;
					const saved = own && effectiveNode(own);
					if (!saved || own === cell || saved.hasAttribute('E'))
						return refuse(what, 'reads another shape');
					return visioFormulaCachedValue(attribute(saved, 'V') ?? '', attribute(saved, 'U'));
				});
			} catch (error) {
				if (!(error instanceof VisioFormulaError)) throw error;
				return refuse(what, 'has limits that cannot be computed here');
			}
		};
		// Visio brings an angle into one turn before it compares it with a limit below zero.
		if (
			limits.some((limit) => redirectCalls(limit).length) ||
			(unit === 'angle' && (asked < 0 || limits.some((limit) => read(limit).value < 0)))
		)
			return refuse(what, 'has limits that cannot be computed here');
		const result = read({ ...ast, args: [{ kind: 'number', ...given }, ...limits] });
		if (result.unit !== unit) return refuse(what, 'has limits in another unit');
		return [
			{
				cell,
				value: result.value,
				formula: replaceFirstArgument(source, 'BOUND', literal(given), true),
			},
		];
	}
	if (!redirectCalls(ast).length) return;
	const target = ast.kind === 'call' && ast.name === 'SETATREF' ? ast.args[0] : undefined;
	if (
		ast.kind !== 'call' ||
		ast.args.length !== 1 ||
		target?.kind !== 'reference' ||
		target.reference.shapeId !== undefined ||
		target.reference.sheet ||
		target.reference.page !== undefined
	)
		return refuse(what, 'passes its value on in a way that is not supported here');
	const next = sheet.byName.get(target.reference.cell.toLowerCase());
	const node = next && effectiveNode(next);
	// A target of the transform would also move what this edit leaves in place.
	if (!next?.section || !node || node.hasAttribute('E') || attribute(node, 'U') === 'STR')
		return refuse(what, 'passes its value on to a cell that cannot be written here');
	if (depth >= MAX_REDIRECTS) return refuse(what, 'passes its value on in a circle');
	const passed = instanceFormulaWrites(sheet, next, asked, unit, what, depth + 1);
	if (!passed && /^\s*GUARD\s*\(/i.test(effectiveFormula(next) ?? ''))
		return refuse(what, 'passes its value on to a guarded cell');
	const writes = passed ?? [{ cell: next, value: asked }];
	const own = cell.local && attribute(cell.local, 'F');
	return [
		{ cell, value: writes[0]!.value, formula: own && own !== 'Inh' ? own : 'Inh' },
		...writes,
	];
}
