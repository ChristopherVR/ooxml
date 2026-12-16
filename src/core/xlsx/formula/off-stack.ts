// Evaluates a formula syntax tree on an explicit heap stack instead of the JavaScript call stack, so
// a deep LAMBDA recursion reaches Excel's depth (MAX_LAMBDA_DEPTH) on any host. The recursive
// evaluator stays the fast path; a LAMBDA body nested past a shallow depth is evaluated here.
import type { CellError } from '../model';
import type { FormulaAst } from './ast';
import { argumentFrame, createContext, finishCall, guard, resolveCall } from './call';
import type { Frame, LazyArg } from './context';
import {
	applyUnary,
	countLambda,
	evaluateNode,
	finishBinary,
	lambdaScope,
	skipsRight,
} from './evaluator';
import type { FunctionSpec } from './functions/types';
import { deref, ifBranch } from './functions/logical';
import { ERR, ErrorSignal, isError, LambdaValue, type Value } from './values';

/** A node the driver evaluates for the step that asked; `lambda` marks a LAMBDA body. */
interface Request {
	readonly node: FormulaAst;
	readonly frame: Frame;
	readonly lambda?: boolean;
}

type Step = Generator<Request, Value, Value>;
type CallNode = Extract<FormulaAst, { type: 'call' }>;
type LazyFn = NonNullable<FunctionSpec['lazy']>;

/**
 * Lazy functions whose implementation may be run again from the start, given the same results for
 * the values it already asked for: they keep no state between runs and catch only `ErrorSignal`
 * (a run repeats only their own small work). Other lazy functions are evaluated recursively.
 */
const REPLAYABLE: ReadonlySet<string> = new Set([
	'IF',
	'IFS',
	'SWITCH',
	'IFERROR',
	'IFNA',
	'LET',
	'AND',
	'OR',
	'XOR',
]);

/** Thrown (not an `Error`, so no stack trace is captured) when a replay needs one more value. */
const NEEDS_VALUE: unique symbol = Symbol('needs value');

type Outcome = { readonly value: Value } | { readonly thrown: unknown };

/** Evaluates `node` without growing the JavaScript stack with the depth of its LAMBDA calls. */
export function evaluateOffStack(node: FormulaAst, frame: Frame): Value {
	const root = step(node, frame);
	if (!root) return evaluateNode(node, frame);
	const steps: Step[] = [root];
	const bodies: boolean[] = [false];
	let input: Value = null;
	let thrown: unknown;
	let throwing = false;
	for (;;) {
		const top = steps[steps.length - 1] as Step;
		let result: IteratorResult<Request, Value>;
		try {
			result = throwing ? top.throw(thrown) : top.next(input);
			throwing = false;
		} catch (e) {
			finish(steps, bodies);
			if (steps.length === 0) throw e;
			throwing = true;
			thrown = e;
			continue;
		}
		if (result.done) {
			finish(steps, bodies);
			if (steps.length === 0) return result.value;
			input = result.value;
			continue;
		}
		const { node: next, frame: nextFrame, lambda = false } = result.value;
		// A node without a step (a constant, reference or name) is evaluated at once; what it
		// throws, or what starting a step throws, goes to the step that asked.
		if (lambda) countLambda(1);
		let started: Step | undefined;
		try {
			started = step(next, nextFrame);
			if (!started) input = evaluateNode(next, nextFrame);
		} catch (e) {
			throwing = true;
			thrown = e;
		}
		if (started) {
			steps.push(started);
			bodies.push(lambda);
			input = null;
		} else if (lambda) countLambda(-1);
	}
}

function finish(steps: Step[], bodies: boolean[]): void {
	steps.pop();
	if (bodies.pop()) countLambda(-1);
}

/**
 * The step that evaluates `node` (one generator per node, never a delegation chain), or nothing
 * when the recursive evaluator's own recursion stays shallow for it.
 */
function step(node: FormulaAst, frame: Frame): Step | undefined {
	switch (node.type) {
		case 'unary':
		case 'percent':
			return unary(node, frame);
		case 'binary':
			return binary(node, frame);
		case 'invoke':
			return invoke(node, frame);
		case 'call':
			return call(node, frame);
		default:
			return undefined;
	}
}

function* unary(node: Extract<FormulaAst, { type: 'unary' | 'percent' }>, frame: Frame): Step {
	return applyUnary(node, yield { node: node.operand, frame }, frame);
}

function* invoke(node: Extract<FormulaAst, { type: 'invoke' }>, frame: Frame): Step {
	if (node.callee.type === 'name' && node.callee.prefix?.book !== undefined) return ERR.REF;
	const callee = yield { node: node.callee, frame };
	const args: Value[] = [];
	for (const arg of node.args) args.push(yield { node: arg, frame });
	const scope = lambdaScope(callee, args);
	if (!(scope instanceof Map)) return scope;
	const inner: Frame = { ...frame, scope, root: undefined };
	return yield { node: (callee as LambdaValue).body, frame: inner, lambda: true };
}

function* binary(node: Extract<FormulaAst, { type: 'binary' }>, frame: Frame): Step {
	const spine: Extract<FormulaAst, { type: 'binary' }>[] = [];
	let leftmost: FormulaAst = node;
	while (leftmost.type === 'binary') {
		spine.push(leftmost);
		leftmost = leftmost.left;
	}
	let value = yield { node: leftmost, frame };
	for (let i = spine.length - 1; i >= 0; i--) {
		const op = spine[i] as Extract<FormulaAst, { type: 'binary' }>;
		if (!skipsRight(op, value))
			value = finishBinary(op, value, yield { node: op.right, frame }, frame);
	}
	return value;
}

/** The step for a call: a LAMBDA, an eager function, IF, or another lazy function. */
function call(node: CallNode, frame: Frame): Step | undefined {
	const target: LambdaValue | FunctionSpec | CellError = resolveCall(node, frame);
	if (isError(target)) return undefined;
	if (target instanceof LambdaValue || !target.lazy) return eager(node, target, frame);
	if (target.name === 'IF') return branch(node, target.lazy, frame);
	return REPLAYABLE.has(target.name) ? replay(node, target.lazy, frame) : undefined;
}

function* eager(node: CallNode, target: LambdaValue | FunctionSpec, frame: Frame): Step {
	const args: Value[] = [];
	for (let i = 0; i < node.args.length; i++) {
		const argFrame = target instanceof LambdaValue ? frame : argumentFrame(target, i, frame);
		args.push(yield { node: node.args[i] as FormulaAst, frame: argFrame });
	}
	if (!(target instanceof LambdaValue)) return finishCall(target, node, args, frame);
	const scope = lambdaScope(target, args);
	if (!(scope instanceof Map)) return scope;
	const inner: Frame = { ...frame, scope, root: undefined };
	return yield { node: target.body, frame: inner, lambda: true };
}

/**
 * IF with a single condition, the usual end of a recursion, evaluated without a replay: the
 * condition, then the branch it selects (`ifBranch` holds the rules). An array condition replays.
 */
function* branch(node: CallNode, lazy: LazyFn, frame: Frame): Step {
	const [test, whenTrue, whenFalse] = node.args;
	let cond: Value;
	let truthy: boolean | CellError | undefined;
	try {
		cond = yield { node: test as FormulaAst, frame };
		const ctx = createContext(frame, node.args);
		truthy = ifBranch(deref(ctx, cond), ctx);
	} catch (e) {
		if (e instanceof ErrorSignal) return e.value;
		throw e;
	}
	if (truthy === undefined) return yield* replay(node, lazy, frame, [{ value: cond }]);
	if (typeof truthy !== 'boolean') return truthy;
	const selected = truthy ? whenTrue : whenFalse;
	if (!selected) return truthy;
	try {
		return yield { node: selected, frame };
	} catch (e) {
		if (e instanceof ErrorSignal) return e.value;
		throw e;
	}
}

/**
 * A lazy function run again from the start each time it asks for a value it does not have yet:
 * the driver evaluates that value, and the next run reads it from `outcomes`.
 */
function* replay(node: CallNode, lazy: LazyFn, frame: Frame, outcomes: Outcome[] = []): Step {
	for (;;) {
		let next = 0;
		let wanted: Request | undefined;
		const evaluate = (n: FormulaAst, f: Frame): Value => {
			const outcome = outcomes[next++];
			if (!outcome) {
				wanted = { node: n, frame: f };
				throw NEEDS_VALUE;
			}
			if ('thrown' in outcome) throw outcome.thrown;
			return outcome.value;
		};
		const ctx = createContext(frame, node.args, evaluate);
		const args: LazyArg[] = node.args.map((arg) => ({
			node: arg,
			get: () => evaluate(arg, frame),
		}));
		try {
			return guard(() => lazy(args, ctx));
		} catch (e) {
			if (e !== NEEDS_VALUE || !wanted) throw e;
		}
		try {
			outcomes.push({ value: yield wanted });
		} catch (e) {
			outcomes.push({ thrown: e });
		}
	}
}
