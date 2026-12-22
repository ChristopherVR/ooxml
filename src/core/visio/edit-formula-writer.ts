import type { VisioGeometryEdit } from './edit-commands';
import { replaceableCell, takesNewValue } from './edit-geometry-admission';
import { cells } from './edit-geometry-cells';
import { indexReachedCells } from './edit-recalculate';
import { referenceKey } from './edit-recalculate-context';
import { isBooleanLiteral, key } from './edit-recalculate-index';
import { createVisioCellEvaluator } from './edit-recalculate-values';
import { executableCellFormula } from './cell-formula';
import {
	evaluateVisioFormula,
	parseVisioFormula,
	visioFormulaCachedValue,
	VisioFormulaError,
	type VisioFormulaAst,
	type VisioFormulaValue,
} from './formula';
import { fail } from './package-common';
import { attribute } from './sheet';

// How a new value is written into a transform cell whose formula takes it: `BOUND` as its first
// argument, `SETATREF` in the cell it names. Any other formula goes with the edit
// (`replaceableCell`). Recorded from Visio 16 in `__fixtures__/replaced-formulas-native.json`;
// the `set_expression` of SETATREF follows
// https://learn.microsoft.com/en-us/office/client-developer/visio/setatref-function

/** One planned write. `cell` is the cell that changes, which may not be the one the edit names. */
export interface VisioFormulaWrite {
	readonly cell: string;
	/** Writes it and returns what puts the saved cell back. */
	apply(): () => void;
}
export interface VisioFormulaWriter {
	/** The edit with each size, pin and angle it changes inside the limits its cell sets. */
	limited<T extends VisioGeometryEdit>(edit: T): T;
	/** Undefined for a cell that takes a plain constant. */
	plan(name: string, value: number): VisioFormulaWrite | undefined;
}

const refuse = (message: string): never => fail('EDIT_PROTECTED_CELL', message);
/** A number as a formula writes it, in the unit it is stored in. */
const literal = (value: VisioFormulaValue): string =>
	`${String(value.value).toUpperCase()}${{ length: 'IN', angle: 'RAD' }[value.unit as string] ?? ''}`;

/**
 * `source` with the first argument of each call of `name` replaced, or with `once` of the first
 * call only. Text in quotes is skipped; linear in the source.
 */
export function replaceFirstArgument(
	source: string,
	name: string,
	value: string,
	once = false,
): string {
	let result = '';
	let copied = 0;
	const token = new RegExp(`"[^"]*"|\\b${name}\\s*\\(`, 'gi');
	for (let call = token.exec(source); call; call = token.exec(source)) {
		if (call[0].startsWith('"')) continue;
		const start = token.lastIndex;
		let depth = 0,
			quoted = false,
			end = start;
		for (; end < source.length; end++) {
			const char = source[end]!;
			if (char === '"') quoted = !quoted;
			else if (quoted) continue;
			else if (char === '(') depth++;
			else if (!depth && (char === ',' || char === ')')) break;
			else if (char === ')') depth--;
		}
		result += source.slice(copied, start) + value;
		copied = end;
		if (once) break;
		token.lastIndex = end;
	}
	return result + source.slice(copied);
}

/** `ast` with each SETATREFEXPR standing for the new value. */
function withNewValue(ast: VisioFormulaAst, value: VisioFormulaValue): VisioFormulaAst {
	if (ast.kind === 'unary') return { ...ast, operand: withNewValue(ast.operand, value) };
	if (ast.kind === 'binary')
		return { ...ast, left: withNewValue(ast.left, value), right: withNewValue(ast.right, value) };
	if (ast.kind !== 'call') return ast;
	if (ast.name === 'SETATREFEXPR') return { kind: 'number', ...value };
	return { ...ast, args: ast.args.map((arg) => withNewValue(arg, value)) };
}

/** The one SETATREF call of a formula. Several would each redirect the value: not supported. */
function redirectCall(ast: VisioFormulaAst) {
	const pending = [ast];
	let found: Extract<VisioFormulaAst, { kind: 'call' }> | undefined;
	while (pending.length) {
		const node = pending.pop()!;
		if (node.kind === 'unary') pending.push(node.operand);
		if (node.kind === 'binary') pending.push(node.left, node.right);
		if (node.kind !== 'call') continue;
		pending.push(...node.args);
		if (node.name !== 'SETATREF') continue;
		if (found) return refuse('A formula with several SETATREF calls cannot take a new value here.');
		found = node;
	}
	return found;
}

/** The writer for one ordinary page shape, or undefined when no cell of it needs one. */
export function visioFormulaWriter(
	roots: ReadonlyMap<string, Element>,
	shape: Element | undefined,
	edit: VisioGeometryEdit,
	check: () => void,
): VisioFormulaWriter | undefined {
	if (!shape || !takesNewValue(shape)) return;
	const own = (cell: string) => ({ pageId: edit.pageId, shapeId: edit.shapeId, cell });
	const unitOf = (name: string) => (name === 'Angle' ? 'angle' : 'length');
	const formulaOf = (name: string) => {
		const source = executableCellFormula(attribute(cells(shape).get(name), 'F'));
		return source ? { source, ast: parseVisioFormula(source, { qualified: true }) } : undefined;
	};
	const bounds = (ast: VisioFormulaAst | undefined) => ast?.kind === 'call' && ast.name === 'BOUND';
	/** Reads the saved drawing: made per value, as an earlier write changes what the next one reads. */
	const evaluate = (name: string, ast: VisioFormulaAst): VisioFormulaValue => {
		const { cells: graph, context } = indexReachedCells(roots, [own(name)], { check });
		const source = createVisioCellEvaluator(
			graph,
			{ check, follow: true, affected: new Set() },
			true,
		);
		try {
			return evaluateVisioFormula(ast, (ref) =>
				isBooleanLiteral(ref)
					? { value: /^true$/i.test(ref.cell) ? 1 : 0, unit: 'scalar' }
					: source(referenceKey(ref, own(name), context)),
			);
		} catch (error) {
			if (!(error instanceof VisioFormulaError)) throw error;
			return refuse(`The formula of ${name} cannot take a new value here: ${error.message}`);
		}
	};
	const limit = (name: string, value: number): number => {
		const ast = formulaOf(name)?.ast;
		if (ast?.kind !== 'call' || !bounds(ast)) return value;
		if (redirectCall(ast)) return refuse(`${name} sets limits on a redirected value.`);
		const result = evaluate(name, {
			...ast,
			args: [{ kind: 'number', value, unit: unitOf(name) }, ...ast.args.slice(1)],
		});
		if (result.unit !== unitOf(name)) return refuse(`The limits of ${name} have another unit.`);
		return result.value;
	};
	/** Sets the given attributes (null removes one) and returns what restores them. */
	const write = (node: Element, values: Record<string, string | null>) => {
		const put = (entries: Record<string, string | null>) => {
			for (const [name, value] of Object.entries(entries))
				if (value === null) node.removeAttribute(name);
				else node.setAttribute(name, value);
		};
		const saved = Object.fromEntries(
			Object.keys(values).map((name) => [name, node.getAttribute(name)]),
		);
		put(values);
		return () => put(saved);
	};
	/** A value the edit leaves as it is saved never asks its limits, which may not be readable. */
	const limitChanged = (name: string, value: number): number =>
		Number(attribute(cells(shape).get(name), 'V')) === value ? value : limit(name, value);
	return {
		limited(given) {
			const edit = { ...given } as VisioGeometryEdit;
			if (edit.type === 'move-shape') {
				edit.x = limitChanged('PinX', edit.x);
				edit.y = limitChanged('PinY', edit.y);
			} else if (edit.type === 'resize-shape') {
				edit.width = limitChanged('Width', edit.width);
				edit.height = limitChanged('Height', edit.height);
			} else if (edit.type === 'rotate-shape') edit.angle = limitChanged('Angle', edit.angle);
			return edit as typeof given;
		},
		plan(name, value) {
			const formula = formulaOf(name);
			if (!formula) return;
			const { ast, source } = formula;
			const asked: VisioFormulaValue = { value, unit: unitOf(name) };
			const cell = cells(shape).get(name)!;
			if (bounds(ast)) {
				const result = limit(name, value);
				const text = replaceFirstArgument(source, 'BOUND', literal(asked), true);
				return { cell: name, apply: () => write(cell, { V: String(result), F: text }) };
			}
			const call = redirectCall(ast);
			if (!call || (ast.kind === 'call' && ast.name === 'GUARD')) return;
			const [target, expression] = call.args;
			if (
				target?.kind !== 'reference' ||
				target.reference.page !== undefined ||
				target.reference.sheet ||
				(target.reference.shapeId ?? edit.shapeId) !== edit.shapeId ||
				call.args.length > 2
			)
				return refuse(`${name} redirects its value in a way that is not supported here.`);
			let result = asked;
			if (expression && !(expression.kind === 'string' && expression.omitted)) {
				// Without SETATREFEVAL Visio writes the expression itself as the formula of the cell.
				if (
					expression.kind !== 'call' ||
					!['SETATREFEVAL', 'SETATREFEXPR'].includes(expression.name)
				)
					return refuse(`${name} redirects a formula, not a value.`);
				if (expression.name === 'SETATREFEVAL') {
					if (expression.args.length !== 1) return refuse(`${name} has an invalid SETATREFEVAL.`);
					result = evaluate(name, withNewValue(expression.args[0]!, asked));
				}
			}
			const { cells: graph } = indexReachedCells(roots, [own(name)], { check });
			const found = graph.get(key(own(target.reference.cell)));
			const node = found?.node;
			if (!node || node.hasAttribute('E') || attribute(node, 'U') === 'STR')
				return refuse(`${name} redirects its value to a cell that cannot be read.`);
			replaceableCell(node);
			const units: Record<string, string | null> = { length: 'IN', angle: 'RAD', scalar: null };
			if (!(result.unit in units))
				return refuse(`${name} redirects a value with an unsupported unit.`);
			const sameUnit = visioFormulaCachedValue('0', attribute(node, 'U')).unit === result.unit;
			return {
				cell: found.cell,
				apply: () => {
					const undo = write(node, {
						V: String(result.value),
						F: null,
						...(sameUnit ? {} : { U: units[result.unit]! }),
					});
					// SETATREFEXPR holds the value it was given last.
					const undoCell = write(cell, {
						F: replaceFirstArgument(source, 'SETATREFEXPR', literal(asked)),
					});
					return () => {
						undoCell();
						undo();
					};
				},
			};
		},
	};
}
