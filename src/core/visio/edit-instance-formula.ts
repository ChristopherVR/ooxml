import {
	holdsItsCell,
	literal,
	redirectCalls,
	replaceFirstArgument,
	setExpression,
	soleRedirect,
	withCalls,
	withNewValue,
} from './edit-formula-text';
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
	const why = ast.kind === 'call' && ast.name === 'BOUND' ? 'limits' : 'values';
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
			return refuse(what, `has ${why} that cannot be computed here`);
		}
	};
	if (ast.kind === 'call' && ast.name === 'BOUND') {
		const limits = ast.args.slice(1);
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
	const [call, more] = redirectCalls(ast);
	if (!call) return;
	const [target, expression] = call.args;
	if (
		more ||
		call.args.length > 2 ||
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
	// Without SETATREFEVAL Visio writes the expression itself as the formula of the cell.
	const evaluated = expression?.kind === 'call' && expression.name === 'SETATREFEVAL';
	const formula = expression && !evaluated ? setExpression(source, literal(given)) : undefined;
	if (
		(evaluated && expression.args.length !== 1) ||
		(expression && !evaluated && (!formula || holdsItsCell(effectiveFormula(next))))
	)
		return refuse(what, 'passes a formula on that cannot be written here');
	const sent = expression
		? read(withNewValue(evaluated ? expression.args[0]! : expression, given))
		: given;
	if (sent.unit !== unit) return refuse(what, 'passes its value on in another unit');
	const passed = instanceFormulaWrites(sheet, next, sent.value, unit, what, depth + 1);
	if (!passed && /^\s*GUARD\s*\(/i.test(effectiveFormula(next) ?? ''))
		return refuse(what, 'passes its value on to a guarded cell');
	const writes = passed ?? [{ cell: next, value: sent.value, ...(formula && { formula }) }];
	const held = { kind: 'number', value: writes[0]!.value, unit } as const;
	const result = ast === call ? held : read(withCalls(ast, () => held));
	if (result.unit !== unit) return refuse(what, 'gives a value in another unit');
	const own = cell.local && attribute(cell.local, 'F');
	// SETATREFEXPR holds the value it was given last, so the formula is then the shape's own.
	const kept = replaceFirstArgument(source, 'SETATREFEXPR', literal(given));
	return [
		{
			cell,
			value: result.value,
			formula: kept !== source || (own && own !== 'Inh') ? kept : 'Inh',
		},
		...writes,
	];
}

/**
 * Whether a move leaves the pin where it is: its value ends at a GUARD, as for an ordinary shape
 * (`edit-guarded-move.ts`). Only redirects to cells of the shape itself are followed.
 */
export function guardedInstancePin(sheet: InstanceSheet, pin: InstanceCell | undefined): boolean {
	let cell = pin;
	for (let step = 0; cell && step <= MAX_REDIRECTS; step++) {
		const source = effectiveFormula(cell);
		const ast = source ? parseVisioFormula(source, { qualified: true }) : undefined;
		if (!ast) return false;
		if (ast.kind === 'call' && ast.name === 'GUARD') return true;
		const target = soleRedirect(ast);
		if (!target || target.shapeId !== undefined || target.sheet || target.page !== undefined)
			return false;
		cell = sheet.byName.get(target.cell.toLowerCase());
	}
	return false;
}
