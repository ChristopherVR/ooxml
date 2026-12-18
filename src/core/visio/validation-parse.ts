import { parseVisioFormula, VisioFormulaError } from './formula';
import type { VisioFormulaAst, VisioFormulaReference } from './formula';
import { RULE_FUNCTIONS } from './validation-functions';
import { unproven } from './validation-values';

const NOT_A_CELL = /^(?:true|false|thetext)$/;
const NAMED_ROW = /^(?:prop|user)\.[a-z_0-9]+(?:\.value)?$/;

export interface ParsedRule {
	ast: VisioFormulaAst;
	/** Shape Data and User cells of the shape itself: an unknown name makes the formula invalid. */
	named: string[];
	/** Every other cell. */
	references: VisioFormulaReference[];
}
/**
 * Visio takes a sign before `^` and repeats `^` from the left, which the formula parser does not.
 * The tree no longer has the parentheses, so an expression that has them is refused too.
 */
const unprovenPower = (node: VisioFormulaAst): boolean =>
	(node.kind === 'unary' && isPower(node.operand)) ||
	(node.kind === 'binary' && node.operator === '^' && isPower(node.right));
const isPower = (node: VisioFormulaAst) => node.kind === 'binary' && node.operator === '^';

/** Every reference of an expression; `filters` also receives the text of its FILTERSET filters. */
export function walkRule(
	node: VisioFormulaAst,
	reference: (reference: VisioFormulaReference) => void,
	filters?: (source: string) => void,
	call?: (name: string, args: readonly VisioFormulaAst[]) => void,
	visit?: (node: VisioFormulaAst) => void,
): void {
	visit?.(node);
	if (node.kind === 'reference') reference(node.reference);
	else if (node.kind === 'unary') walkRule(node.operand, reference, filters, call, visit);
	else if (node.kind === 'binary') {
		walkRule(node.left, reference, filters, call, visit);
		walkRule(node.right, reference, filters, call, visit);
	} else if (node.kind === 'call') {
		call?.(node.name, node.args);
		const filter = node.name === 'FILTERSET' ? node.args[1] : undefined;
		if (filter?.kind === 'string') filters?.(filter.value);
		for (const argument of node.args) walkRule(argument, reference, filters, call, visit);
	}
}

/** What reading an expression costs of the work limit all rules share. */
export const parsingSteps = (source: string) => 1 + (source.length >> 3);

/** Parses an expression, and finds the names it would be invalid without. */
export function parseRule(source: string): ParsedRule {
	let ast: VisioFormulaAst;
	try {
		ast = parseVisioFormula(source, { qualified: true });
	} catch (error) {
		// The parser reads a part of the language; what it refuses is not known to be wrong.
		if (error instanceof VisioFormulaError) return unproven('the expression');
		throw error;
	}
	const named = new Set<string>();
	const references: VisioFormulaReference[] = [];
	walkRule(
		ast,
		(reference) => {
			const { shapeId, sheet, page } = reference;
			const name = reference.cell.toLowerCase();
			const local = shapeId === undefined && !sheet && page === undefined;
			if (local && NAMED_ROW.test(name)) named.add(name);
			else if (!local || !NOT_A_CELL.test(name)) references.push(reference);
		},
		undefined,
		(name, args) => {
			const count = RULE_FUNCTIONS.get(name);
			if (!count) unproven(name);
			else if (args.length < count[0] || args.length > count[1])
				unproven(`${name} with ${args.length} arguments`);
		},
		(part) => {
			if (unprovenPower(part)) unproven('a sign or a second ^ next to ^');
		},
	);
	return { ast, named: [...named], references };
}
