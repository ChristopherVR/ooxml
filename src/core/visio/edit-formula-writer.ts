import type { VisioGeometryEdit } from './edit-commands';
import { guardedMovePin } from './edit-guarded-move';
import { takesNewValue } from './edit-geometry-admission';
import { indexReachedCells, type VisioCellKey } from './edit-recalculate';
import { referenceKey, visioRecalculationContext } from './edit-recalculate-context';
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
import {
	holdsItsCell,
	literal,
	redirectCalls,
	replaceFirstArgument,
	setExpression,
	withCalls,
	withNewValue,
} from './edit-formula-text';
import { fail } from './package-common';
import { attribute, children } from './sheet';

// How a new value is written into a transform cell whose formula takes it: `BOUND` as its first
// argument, `SETATREF` in the cell it names, which takes it by the same rules. Any other formula
// goes with the edit (`replaceableCell`). Recorded from Visio 16 in
// `__fixtures__/replaced-formulas-native.json` and `__fixtures__/redirected-values-native.json`;
// the `set_expression` of SETATREF follows
// https://learn.microsoft.com/en-us/office/client-developer/visio/setatref-function

/** One planned write. `cells` are the cells that change, which may not hold the one the edit names. */
export interface VisioFormulaWrite {
	readonly cells: readonly VisioCellKey[];
	readonly nodes: readonly Element[];
	/** Writes them and returns what puts the saved cells back. */
	apply(): () => void;
}
export interface VisioFormulaWriter {
	/** The edit with each size, pin, angle and line end it changes as the formula of its cell leaves it. */
	limited<T extends VisioGeometryEdit>(
		edit: T,
		glueShapes?: ReadonlySet<Element>,
	): {
		edit: T;
		/** The move still checks this pin's lock but leaves the guarded coordinate alone. */
		heldPin: 'PinX' | 'PinY' | undefined;
	};
	/** What the cell holds once `value` is written to it. */
	settled(name: string, value: number): number;
	/** Undefined for a cell that takes a plain constant. */
	plan(name: string, value: number): VisioFormulaWrite | undefined;
}

/** SETATREF may name a cell that redirects in turn. Real chains are one or two long. */
const MAX_REDIRECTS = 8;
/** Cells one new value may be worked out for: calls that branch at each step of a chain multiply. */
const MAX_RESOLVED = 256;
const UNITS: Readonly<Record<string, string | null>> = { length: 'IN', angle: 'RAD', scalar: null };
const refuse = (message: string): never => fail('EDIT_PROTECTED_CELL', message);
/** Another shape may lend a value cell; writing its transform would move it past its own rules. */
const VALUE_CELL = /^(User|Prop|Scratch)\./i;

interface NodeWrite {
	readonly id: string;
	readonly cell: VisioCellKey;
	readonly node: Element;
	readonly values: Readonly<Record<string, string | null>>;
	/** A cell of the page sheet, which is saved with the pages part. */
	readonly ofPage: boolean;
	/** The value it leaves in the cell, to tell two redirects to one cell apart. */
	readonly result: number;
}
interface Outcome {
	readonly result: VisioFormulaValue;
	readonly writes: readonly NodeWrite[];
}

/** The writer for one ordinary page shape, line or group, or undefined when no cell needs one. */
export function visioFormulaWriter(
	roots: ReadonlyMap<string, Element>,
	shape: Element | undefined,
	edit: VisioGeometryEdit,
	check: () => void,
): VisioFormulaWriter | undefined {
	if (!shape || !takesNewValue(shape)) return;
	const own = (cell: string) => ({ pageId: edit.pageId, shapeId: edit.shapeId, cell });
	const unitOf = (name: string) =>
		name === 'Angle' ? 'angle' : name.startsWith('Flip') ? 'scalar' : 'length';

	/** What writing `asked` to the cell `name` does. Reads the saved drawing, writes nothing. */
	const resolve = (name: string, asked: VisioFormulaValue): Outcome => {
		// Made per value, as an earlier write changes what the next one reads.
		const { cells: graph, context } = indexReachedCells(roots, [own(name)], { check });
		const source = createVisioCellEvaluator(
			graph,
			{ check, follow: true, affected: new Set() },
			true,
		);
		const evaluate = (owner: VisioCellKey, ast: VisioFormulaAst): VisioFormulaValue => {
			try {
				return evaluateVisioFormula(ast, (ref) =>
					isBooleanLiteral(ref)
						? { value: /^true$/i.test(ref.cell) ? 1 : 0, unit: 'scalar' }
						: source(referenceKey(ref, owner, context)),
				);
			} catch (error) {
				if (!(error instanceof VisioFormulaError)) throw error;
				return refuse(
					`The formula of ${owner.cell} cannot take a new value here: ${error.message}`,
				);
			}
		};
		/** A cell that several calls name takes the same value the same way. */
		const known = new Map<string, Outcome>();
		const write = (id: string, given: VisioFormulaValue, depth: number): Outcome => {
			const request = `${given.value} ${given.unit} ${id}`;
			let outcome = known.get(request);
			if (!outcome) {
				check();
				if (known.size >= MAX_RESOLVED)
					return refuse(`${name} redirects its value to too many cells.`);
				outcome = place(id, given, depth);
				known.set(request, outcome);
			}
			return outcome;
		};
		const place = (id: string, given: VisioFormulaValue, depth: number): Outcome => {
			const item = graph.get(id);
			const node = item?.node;
			if (!item || !node || node.hasAttribute('E') || attribute(node, 'U') === 'STR')
				return refuse(`${name} redirects its value to a cell that cannot be read.`);
			if (item.pageId !== edit.pageId)
				return refuse(`${name} redirects its value to another page.`);
			if (item.shapeId !== edit.shapeId && !VALUE_CELL.test(item.cell))
				return refuse(`${name} redirects its value to the position or format of another shape.`);
			if (attribute(node, 'F') === 'Inh')
				return refuse(`${name} redirects its value to a cell a master computes.`);
			const cell = { pageId: item.pageId, shapeId: item.shapeId, cell: item.cell };
			const put = (values: NodeWrite['values'], result: VisioFormulaValue): Outcome => ({
				result,
				writes: [{ id, cell, node, values, ofPage: !item.shapeId, result: result.value }],
			});
			const text = executableCellFormula(attribute(node, 'F'));
			const ast = text ? parseVisioFormula(text, { qualified: true }) : undefined;
			const constant = (): Outcome => {
				if (!(given.unit in UNITS))
					return refuse(`${name} redirects a value with an unsupported unit.`);
				const sameUnit = visioFormulaCachedValue('0', attribute(node, 'U')).unit === given.unit;
				return put(
					{ V: String(given.value), F: null, ...(sameUnit ? {} : { U: UNITS[given.unit]! }) },
					given,
				);
			};
			if (!text || !ast) return constant();
			if (ast.kind === 'call' && ast.name === 'GUARD')
				return refuse(`${name} redirects its value to a guarded cell.`);
			if (ast.kind === 'call' && ast.name === 'BOUND') {
				const limits = ast.args.slice(1);
				if (limits.some((limit) => redirectCalls(limit).length))
					return refuse(`The limits of ${item.cell} redirect a value.`);
				// Visio brings an angle into one turn before it compares it with a limit below zero.
				if (given.unit === 'angle')
					for (const limit of limits) {
						const { value, unit } = evaluate(cell, limit);
						if (unit === 'angle' && (value < 0 || given.value < 0))
							return refuse(`${item.cell} limits an angle below zero.`);
					}
				const result = evaluate(cell, { ...ast, args: [{ kind: 'number', ...given }, ...limits] });
				if (result.unit !== given.unit)
					return refuse(`The limits of ${item.cell} have another unit.`);
				return put(
					{
						V: String(result.value),
						F: replaceFirstArgument(text, 'BOUND', literal(given), true),
					},
					result,
				);
			}
			const calls = redirectCalls(ast);
			if (!calls.length) return constant();
			if (depth >= MAX_REDIRECTS) return refuse(`${name} redirects its value in a circle.`);
			const writes = new Map<string, NodeWrite>();
			const results = new Map<VisioFormulaAst, VisioFormulaValue>();
			for (const call of calls) {
				const [target, expression] = call.args;
				if (target?.kind !== 'reference' || call.args.length > 2)
					return refuse(`${item.cell} redirects its value in a way that is not supported here.`);
				const targetId = referenceKey(target.reference, cell, context);
				let outcome: Outcome;
				if (!expression || (expression.kind === 'string' && expression.omitted))
					outcome = write(targetId, given, depth + 1);
				else if (expression.kind === 'call' && expression.name === 'SETATREFEVAL') {
					if (expression.args.length !== 1)
						return refuse(`${item.cell} has an invalid SETATREFEVAL.`);
					const value = evaluate(cell, withNewValue(expression.args[0]!, given));
					outcome = write(targetId, value, depth + 1);
				} else {
					// Without SETATREFEVAL Visio writes the expression itself as the formula of the cell.
					const formula = setExpression(text, literal(given));
					const targetNode = graph.get(targetId)?.node;
					if (
						!formula ||
						calls.length > 1 ||
						target.reference.sheet ||
						(target.reference.shapeId ?? cell.shapeId) !== cell.shapeId ||
						holdsItsCell(executableCellFormula(attribute(targetNode, 'F')))
					)
						return refuse(`${item.cell} redirects a formula that is not supported here.`);
					outcome = write(targetId, evaluate(cell, withNewValue(expression, given)), depth + 1);
					outcome = {
						...outcome,
						writes: outcome.writes.map((one) => ({
							...one,
							values: { ...one.values, F: formula },
						})),
					};
				}
				results.set(call, outcome.result);
				for (const one of outcome.writes) {
					const same = writes.get(one.id);
					if (same && same.result !== one.result)
						return refuse(`${item.cell} redirects two values to one cell.`);
					writes.set(one.id, one);
				}
			}
			const result = evaluate(
				cell,
				withCalls(ast, (call) => {
					const value = results.get(call);
					return value && { kind: 'number', ...value };
				}),
			);
			// SETATREFEXPR holds the value it was given last. The value of the cell is recalculated.
			const kept = replaceFirstArgument(text, 'SETATREFEXPR', literal(given));
			return {
				result,
				writes: [...writes.values(), ...(kept === text ? [] : put({ F: kept }, result).writes)],
			};
		};
		return write(key(own(name)), asked, 0);
	};
	const planned = (name: string, value: number): Outcome | undefined => {
		const node = children(shape, 'Cell').find((cell) => attribute(cell, 'N') === name);
		const text = executableCellFormula(attribute(node, 'F'));
		const ast = text ? parseVisioFormula(text, { qualified: true }) : undefined;
		if (!ast || (ast.kind === 'call' && ast.name === 'GUARD')) return;
		if (!(ast.kind === 'call' && ast.name === 'BOUND') && !redirectCalls(ast).length) return;
		return resolve(name, { value, unit: unitOf(name) });
	};
	const settled = (name: string, value: number): number => {
		const outcome = planned(name, value);
		if (outcome && outcome.result.unit !== unitOf(name))
			return refuse(`The formula of ${name} gives another unit.`);
		return outcome?.result.value ?? value;
	};
	const saved = (name: string) =>
		Number(
			attribute(
				children(shape, 'Cell').find((cell) => attribute(cell, 'N') === name),
				'V',
			),
		);
	/** A value the edit leaves as it is saved never asks its formula, which may not be readable. */
	const changed = (name: string, value: number): number =>
		saved(name) === value ? value : settled(name, value);
	return {
		limited(given, glueShapes) {
			const heldPin = glueShapes && guardedMovePin(roots, shape, given, check, glueShapes);
			const edit = { ...given } as VisioGeometryEdit;
			if (edit.type === 'move-shape') {
				edit.x = heldPin === 'PinX' ? saved('PinX') : changed('PinX', edit.x);
				edit.y = heldPin === 'PinY' ? saved('PinY') : changed('PinY', edit.y);
			} else if (edit.type === 'resize-shape') {
				edit.width = changed('Width', edit.width);
				edit.height = changed('Height', edit.height);
			} else if (edit.type === 'rotate-shape') edit.angle = changed('Angle', edit.angle);
			else if (edit.type === 'move-line-endpoint') {
				const end = edit.endpoint === 'begin' ? 'Begin' : 'End';
				edit.x = changed(`${end}X`, edit.x);
				edit.y = changed(`${end}Y`, edit.y);
			}
			return { edit: edit as typeof given, heldPin };
		},
		settled,
		plan(name, value) {
			const outcome = planned(name, value);
			if (!outcome) return;
			return {
				cells: outcome.writes.map((write) => write.cell),
				nodes: outcome.writes.map((write) => write.node),
				apply: () => {
					const undo = outcome.writes.map(({ node, values, ofPage }) => {
						const before = Object.keys(values).map(
							(name) => [name, node.getAttribute(name)] as const,
						);
						const put = (entries: Iterable<readonly [string, string | null]>) => {
							for (const [name, value] of entries)
								if (value === null) node.removeAttribute(name);
								else node.setAttribute(name, value);
						};
						put(Object.entries(values));
						if (ofPage) visioRecalculationContext(roots)?.dirtySheets.add('pages');
						return () => put(before);
					});
					return () => undo.reverse().forEach((restore) => restore());
				},
			};
		},
	};
}
