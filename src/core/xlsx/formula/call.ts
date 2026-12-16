// Function calls: argument evaluation, dynamic-array lifting and the context implementations see.
import type { CellError } from '../model';
import { FormulaError, type FormulaAst, normalizeLocalName } from './ast';
import type { CallContext, Frame, LazyArg } from './context';
import { currentDate1904 } from './date-serial';
import { evaluateDefinedName, evaluateNode, invokeLambda } from './evaluator';
import { getFunction } from './functions/registry';
import { type FunctionSpec, paramKind } from './functions/types';
import { broadcastShape, pick } from './operators';
import { parseFormula } from './parser';
import { implicitIntersection, toMatrix } from './references';
import {
	chargeWork,
	ERR,
	err,
	ErrorSignal,
	LambdaValue,
	Matrix,
	RefValue,
	type Scalar,
	type Scope,
	type Value,
} from './values';

/** Runs `fn`, returning the error a thrown `ErrorSignal` carries. */
export const guard = (fn: () => Value): Value => {
	try {
		return fn();
	} catch (e) {
		if (e instanceof ErrorSignal) return e.value;
		throw e;
	}
};

/** Aggregates whose result depends on nothing but the values of their arguments. */
const RANGE_AGGREGATES: ReadonlySet<string> = new Set([
	'SUM',
	'PRODUCT',
	'COUNT',
	'COUNTA',
	'AVERAGE',
	'MAX',
	'MIN',
	'MEDIAN',
]);

/** Smaller ranges are summed faster than a shared result could be looked up. */
const MIN_MEMOIZED_CELLS = 64;

/** Identifies an aggregate over ranges large enough for its result to be worth sharing. */
function aggregateKey(spec: FunctionSpec, args: readonly Value[]): string | undefined {
	if (!args.length || !RANGE_AGGREGATES.has(spec.name)) return undefined;
	let cells = 0;
	for (const arg of args) {
		if (!(arg instanceof RefValue)) return undefined;
		for (const { range } of arg.areas)
			cells += (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1);
	}
	if (cells < MIN_MEMOIZED_CELLS) return undefined;
	let key = spec.name;
	for (const arg of args as readonly RefValue[])
		for (const { sheet, range } of arg.areas)
			key += `|${sheet}:${range.start.row}:${range.start.col}:${range.end.row}:${range.end.col}`;
	return key;
}

type CallNode = Extract<FormulaAst, { type: 'call' }>;

/**
 * What a call node calls: a LAMBDA (a local variable or a defined name), a built-in function whose
 * argument count fits, or the error the call returns. `callFunction` repeats these rules inline.
 */
export function resolveCall(node: CallNode, frame: Frame): LambdaValue | FunctionSpec | CellError {
	const local = frame.scope?.get(normalizeLocalName(node.rawName));
	if (local instanceof LambdaValue) return local;
	const spec = getFunction(node.name);
	if (!spec || (spec.provider && !frame.host.providers?.[spec.provider])) {
		const named = evaluateDefinedName(node.rawName, frame.sheet, false, frame);
		return named instanceof LambdaValue ? named : ERR.NAME;
	}
	if (node.args.length < spec.minArgs || node.args.length > spec.maxArgs) return ERR.VALUE;
	if (
		spec.missingRequiredError &&
		node.args.slice(0, spec.minArgs).some((arg) => arg.type === 'missing')
	)
		return err(spec.missingRequiredError);
	return spec;
}

/** The frame argument `index` of an eagerly evaluated function is evaluated in. */
export function argumentFrame(spec: FunctionSpec, index: number, frame: Frame): Frame {
	return frame.legacy && paramKind(spec, index) === 'any' ? { ...frame, legacy: false } : frame;
}

/** Evaluates a function call node. */
export function callFunction(node: CallNode, frame: Frame): Value {
	// The rules of `resolveCall`, inline on this hot path.
	const local = frame.scope?.get(normalizeLocalName(node.rawName));
	if (local instanceof LambdaValue) {
		return invokeLambda(
			local,
			node.args.map((a) => evaluateNode(a, frame)),
			frame,
		);
	}
	const spec = getFunction(node.name);
	if (!spec || (spec.provider && !frame.host.providers?.[spec.provider])) {
		const named = evaluateDefinedName(node.rawName, frame.sheet, false, frame);
		if (named instanceof LambdaValue) {
			return invokeLambda(
				named,
				node.args.map((a) => evaluateNode(a, frame)),
				frame,
			);
		}
		return ERR.NAME;
	}
	if (node.args.length < spec.minArgs || node.args.length > spec.maxArgs) return ERR.VALUE;
	if (
		spec.missingRequiredError &&
		node.args.slice(0, spec.minArgs).some((arg) => arg.type === 'missing')
	)
		return err(spec.missingRequiredError);
	if (spec.lazy) {
		const lazy = spec.lazy;
		const ctx = createContext(frame, node.args);
		const args: LazyArg[] = node.args.map((arg) => ({
			node: arg,
			get: () => evaluateNode(arg, frame),
		}));
		return guard(() => lazy(args, ctx));
	}
	const args = node.args.map((arg, i) => evaluateNode(arg, argumentFrame(spec, i, frame)));
	return finishCall(spec, node, args, frame);
}

/** Calls an eagerly evaluated function with its evaluated arguments. */
export function finishCall(spec: FunctionSpec, node: CallNode, args: Value[], frame: Frame): Value {
	const ctx = createContext(frame, node.args);
	for (let i = 0; i < args.length; i++) {
		const fallback = spec.missingDefaults?.[i];
		if (node.args[i]?.type === 'missing' && fallback !== undefined)
			args[i] = typeof fallback === 'function' ? guard(() => fallback(args, ctx)) : fallback;
	}
	const key = frame.host.memoized ? aggregateKey(spec, args) : undefined;
	const apply = () => applyFunction(spec, args, ctx);
	return key ? (frame.host.memoized?.(key, apply) ?? apply()) : apply();
}

/** Calls a function implementation, lifting it over arrays passed to `value` parameters. */
export function applyFunction(spec: FunctionSpec, args: Value[], ctx: CallContext): Value {
	const fn = spec.fn;
	if (!fn) return ERR.VALUE;
	const lifted: Matrix[] = [];
	const scalarRefs = spec.scalarRefParams;
	if (scalarRefs)
		for (const i of scalarRefs) {
			const arg = args[i];
			if (arg instanceof RefValue && !arg.isCell()) return ERR.VALUE;
		}
	for (let i = 0; i < args.length; i++) {
		if (paramKind(spec, i) !== 'value') continue;
		let arg = args[i] as Value;
		if (arg instanceof RefValue) {
			if (ctx.frame.legacy && !arg.isCell()) arg = ctx.toScalar(arg);
			else if (arg.isCell()) {
				const area = arg.areas[0];
				arg = area ? ctx.readCell(area.sheet, area.range.start.row, area.range.start.col) : null;
			} else {
				try {
					arg = ctx.toMatrix(arg);
				} catch (e) {
					if (e instanceof ErrorSignal) return e.value;
					throw e;
				}
			}
		}
		if (arg instanceof Matrix) {
			if (arg.rows === 1 && arg.cols === 1) arg = arg.get(0, 0);
			else lifted.push(arg);
		}
		args[i] = arg;
	}
	if (lifted.length === 0) return guard(() => fn(args, ctx));
	const elementAt = (r: number, c: number): Value[] =>
		args.map((arg, i) =>
			arg instanceof Matrix && paramKind(spec, i) === 'value' ? pick(arg, r, c) : arg,
		);
	// Every element repeats the call's scan: the whole lift is charged before any of it runs.
	const liftWork = spec.liftWork;
	if (liftWork) {
		let work = 0;
		const rows = Math.max(...lifted.map((m) => m.rows));
		const cols = Math.max(...lifted.map((m) => m.cols));
		for (let r = 0; r < rows; r++)
			for (let c = 0; c < cols; c++) work += liftWork(elementAt(r, c), ctx);
		chargeWork(work);
	}
	return broadcastShape(lifted, (r, c) =>
		toElement(
			guard(() => fn(elementAt(r, c), ctx)),
			ctx,
		),
	);
}

function toElement(value: Value, ctx: CallContext): Scalar {
	if (value instanceof Matrix) return value.get(0, 0);
	if (value instanceof RefValue) return ctx.toScalar(value);
	if (value instanceof LambdaValue) return ERR.CALC;
	return value;
}

/**
 * Builds the context passed to function implementations; `evaluate` replaces how the nodes it
 * evaluates in its own frame (`evaluate`, not `callLambda`) are evaluated.
 */
export function createContext(
	frame: Frame,
	args: readonly FormulaAst[],
	evaluate: (node: FormulaAst, frame: Frame) => Value = evaluateNode,
): CallContext {
	const host = frame.host;
	return {
		frame,
		workbook: host.workbook,
		sheet: frame.sheet,
		row: frame.row,
		col: frame.col,
		date1904: currentDate1904(),
		isArgumentOmitted: (index) => args[index] === undefined || args[index]?.type === 'missing',
		toMatrix: (value) => toMatrix(host, value),
		toScalar: (value) => implicitIntersection(value, frame),
		forEach(value, visit) {
			if (value instanceof RefValue) {
				for (const area of value.areas) {
					host.forEachStored(area.sheet, area.range, (v) => visit(v, 'ref'));
				}
				return;
			}
			if (value instanceof Matrix) {
				value.forEachValue((v) => visit(v, 'array'));
				return;
			}
			if (value instanceof LambdaValue) throw new ErrorSignal(ERR.CALC);
			visit(value, 'direct');
		},
		readCell: (sheet, row, col) => host.readCell(sheet, row, col),
		evaluate: (node, scope?: Scope) =>
			evaluate(node, scope ? { ...frame, scope, root: undefined } : { ...frame, root: undefined }),
		callLambda: (fn, args) => invokeLambda(fn, args, frame),
		parseReference(text) {
			let ast: FormulaAst;
			try {
				ast = parseFormula(text.trim());
			} catch (e) {
				if (e instanceof FormulaError) return undefined;
				throw e;
			}
			if (ast.type !== 'ref' && ast.type !== 'name' && ast.type !== 'binary') return undefined;
			if (ast.type === 'binary' && ast.op !== ':') return undefined;
			const value = evaluateNode(ast, { ...frame, root: undefined });
			return value instanceof RefValue ? value : undefined;
		},
	};
}
