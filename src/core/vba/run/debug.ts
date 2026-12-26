import { VBA_NAME, VbaProtocolError, WireMeter } from './wire';

export interface VbaSourceLine {
	readonly module: string;
	/** The 1-based physical line in the source sent to the Worker. */
	readonly line: number;
}

export interface VbaBreakpoint extends VbaSourceLine {
	/**
	 * Pause only when this expression is True, as `If` reads it. It is evaluated like a watch, in
	 * the frame about to run the line. An error in it pauses (`conditionError`).
	 */
	readonly condition?: string;
}

/** Applies to one explicit run and any procedures it invokes. */
export interface VbaDebugSettings {
	readonly breakOnEntry?: boolean;
	readonly breakpoints?: readonly VbaBreakpoint[];
}

export type VbaDebugCommand = 'continue' | 'stepInto' | 'stepOver' | 'stepOut' | 'stop';

export interface VbaDebugLocation extends VbaSourceLine {
	readonly procedure: string;
	readonly column: number;
}

/** A copy of scalar data, or a container with its type name and first level of members. */
export interface VbaDebugValue {
	readonly vt: number;
	readonly value: string | number | boolean | null;
	readonly tailByte?: number;
	readonly truncated?: true;
	readonly typeName?: string;
	readonly members?: readonly VbaDebugMember[];
	readonly membersTruncated?: true;
}

/** A named debug value: a variable, a record or object field, or an array element (`(1, 2)`). */
export interface VbaDebugMember extends VbaDebugValue {
	readonly name: string;
}

export interface VbaDebugLocal extends VbaDebugValue {
	readonly name: string;
}

/**
 * Why an expression has no value: `syntax` (not one expression, or a compile error), `name`
 * (`name` is not a scalar local or a constant of the paused frame), `runtime` (a VBA error),
 * `limit` (out of time), `type` (the result is an object, array or record), `frame` (a
 * breakpoint's condition in a synchronous property, which has already returned) or `statement`
 * (Immediate code that does more than print while the run is paused).
 */
export interface VbaEvaluationError {
	readonly reason: 'syntax' | 'name' | 'runtime' | 'limit' | 'type' | 'frame' | 'statement';
	readonly name?: string;
	readonly number?: number;
	readonly description?: string;
}

export type VbaEvaluation =
	| { readonly value: VbaDebugValue; readonly error?: undefined }
	| { readonly error: VbaEvaluationError; readonly value?: undefined };

/** Most expressions one request evaluates, and the most characters in each. */
export const MAX_EVALUATIONS = 64;
export const MAX_EVALUATION_CHARS = 8192;
export const MAX_CONDITION_CHARS = 1024;
/** Most top-level variables returned by `inspect`. */
export const MAX_INSPECT_VARIABLES = 256;
/** Most members returned for one container (array, UDT, class instance). */
export const MAX_INSPECT_MEMBERS = 100;
/** Deepest nesting of container members in an inspector payload. */
export const MAX_INSPECT_DEPTH = 4;
/** Most characters in a paused-frame assignment statement. */
export const MAX_ASSIGN_CHARS = 8192;
/** Time one request may compute, in milliseconds; the page stops the Worker `graceMillis` later. */
export const EVALUATION_MILLIS = 1000;

export interface VbaDebugFrame extends VbaDebugLocation {
	readonly locals: readonly VbaDebugLocal[];
	readonly localsTruncated?: true;
}

export interface VbaDebugPause {
	readonly reason: 'entry' | 'breakpoint' | 'pause' | 'step' | 'stop' | 'assert';
	/** The statement about to execute comes first. */
	readonly stack: readonly VbaDebugFrame[];
	readonly stackTruncated?: true;
	/** A synchronous property access or initializer could not wait for the page. */
	readonly deferredFrom?: VbaDebugLocation;
	/** Why the breakpoint's condition could not be checked; the run paused for that. */
	readonly conditionError?: VbaEvaluationError;
}

export type VbaPauseHandler = (
	pause: VbaDebugPause,
	signal: AbortSignal,
) => VbaDebugCommand | Promise<VbaDebugCommand>;

export function isCommand(value: unknown): value is VbaDebugCommand {
	return (
		value === 'continue' ||
		value === 'stepInto' ||
		value === 'stepOver' ||
		value === 'stepOut' ||
		value === 'stop'
	);
}

function invalid(): never {
	throw new VbaProtocolError('Invalid macro debugger message.');
}

function fields(value: unknown) {
	if (value === null || typeof value !== 'object' || Array.isArray(value)) invalid();
	return value as Record<string, unknown>;
}

function list(value: unknown, max: number): unknown[] {
	if (!Array.isArray(value) || value.length > max) invalid();
	return value;
}

function index(value: unknown, max = 2 * 1024 * 1024) {
	if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0 || value > max)
		invalid();
	return value;
}

function flag(value: unknown) {
	if (value !== undefined && typeof value !== 'boolean') invalid();
	return value;
}

export function debugSettings(value: unknown, meter = new WireMeter()): VbaDebugSettings {
	const settings = fields(value);
	const points = settings.breakpoints;
	const breakpoints =
		points === undefined
			? []
			: list(points, 1024).map((raw) => {
					const item = fields(raw);
					const module = meter.text(item.module, 'A breakpoint module', 128);
					const line = index(item.line);
					if (!line || !VBA_NAME.test(module)) invalid();
					const condition =
						item.condition === undefined
							? ''
							: meter.text(item.condition, 'A breakpoint condition', MAX_CONDITION_CHARS).trim();
					return { module, line, ...(condition && { condition }) };
				});
	return { ...(flag(settings.breakOnEntry) && { breakOnEntry: true }), breakpoints };
}

function location(frame: Record<string, unknown>, meter: WireMeter): VbaDebugLocation {
	return {
		module: meter.text(frame.module, 'A module name', 128),
		procedure: meter.text(frame.procedure, 'A procedure name', 128),
		line: index(frame.line),
		column: index(frame.column),
	};
}

function local(raw: unknown, meter: WireMeter): VbaDebugLocal {
	return { name: meter.text(fields(raw).name, 'A local name', 128), ...scalar(raw, meter) };
}

function scalar(raw: unknown, meter: WireMeter): VbaDebugValue {
	const item = fields(raw);
	const vt = index(item.vt, 20);
	const value = item.value;
	const truncated = flag(item.truncated);
	if (vt === 8) {
		const text = meter.text(value, 'A local string', 256);
		if (truncated && item.tailByte !== undefined) invalid();
		return {
			vt,
			value: text,
			...(item.tailByte !== undefined && { tailByte: index(item.tailByte, 255) }),
			...(truncated && { truncated: true }),
		};
	}
	if (truncated || item.tailByte !== undefined) invalid();
	if (vt === 6 || vt === 14 || vt === 20) {
		const number = meter.text(value, 'An exact local number', 40);
		if (!/^-?\d+(?:\.\d+)?$/u.test(number)) invalid();
		return { vt, value: number };
	}
	if ((vt === 0 || vt === 1) && value === null) return { vt, value };
	if (vt === 11 && typeof value === 'boolean') return { vt, value };
	if ([2, 3, 4, 5, 7, 10, 17].includes(vt) && typeof value === 'number' && Number.isFinite(value))
		return { vt, value };
	return invalid();
}

export function debugPause(value: unknown, meter: WireMeter): VbaDebugPause {
	const data = fields(value);
	const reason = data.reason;
	if (
		reason !== 'entry' &&
		reason !== 'breakpoint' &&
		reason !== 'pause' &&
		reason !== 'step' &&
		reason !== 'stop' &&
		reason !== 'assert'
	)
		invalid();
	const stack = list(data.stack, 32).map((raw): VbaDebugFrame => {
		const frame = fields(raw);
		return {
			...location(frame, meter),
			locals: list(frame.locals, 32).map((item) => local(item, meter)),
			...(flag(frame.localsTruncated) && { localsTruncated: true }),
		};
	});
	if (!stack.length || data.synchronous !== undefined) invalid();
	return {
		reason,
		stack,
		...(flag(data.stackTruncated) && { stackTruncated: true }),
		...(data.deferredFrom !== undefined && {
			deferredFrom: location(fields(data.deferredFrom), meter),
		}),
		...(data.conditionError !== undefined && {
			conditionError: evaluationError(data.conditionError, meter),
		}),
	};
}

/** Checks what a page asks to evaluate. */
export function evaluationCode(value: unknown, meter: WireMeter): string[] {
	return list(value, MAX_EVALUATIONS).map((code) =>
		meter.text(code, 'An expression', MAX_EVALUATION_CHARS),
	);
}

export function frameIndex(value: unknown): number {
	return index(value, 31);
}

function evaluationError(value: unknown, meter: WireMeter): VbaEvaluationError {
	const { reason, name, number, description } = fields(value);
	if (
		reason !== 'syntax' &&
		reason !== 'name' &&
		reason !== 'runtime' &&
		reason !== 'limit' &&
		reason !== 'type' &&
		reason !== 'frame' &&
		reason !== 'statement'
	)
		invalid();
	if (number !== undefined && (typeof number !== 'number' || !Number.isSafeInteger(number)))
		invalid();
	return {
		reason,
		...(name !== undefined && { name: meter.text(name, 'A name', 255) }),
		...(number !== undefined && { number }),
		...(description !== undefined && {
			description: meter.text(description, 'An error description', 1024),
		}),
	};
}

const CONTAINER_ELEM_VTS = new Set([0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 17, 20, 36]);

function isContainerVt(vt: number): boolean {
	return vt === 9 || vt === 36 || (vt >= 8192 && CONTAINER_ELEM_VTS.has(vt - 8192));
}

function debugValue(raw: unknown, meter: WireMeter, depth = 0): VbaDebugValue {
	meter.item();
	const item = fields(raw);
	const vt = index(item.vt, 8228);
	const typeName =
		item.typeName === undefined ? undefined : meter.text(item.typeName, 'A type name', 128);
	if (isContainerVt(vt)) {
		if (item.value !== null || item.truncated !== undefined || item.tailByte !== undefined)
			invalid();
		const membersTruncated = flag(item.membersTruncated);
		let members: VbaDebugMember[] | undefined;
		if (item.members !== undefined) {
			if (depth >= MAX_INSPECT_DEPTH) invalid();
			members = list(item.members, MAX_INSPECT_MEMBERS).map((m) =>
				debugMember(m, meter, depth + 1),
			);
		}
		return {
			vt,
			value: null,
			...(typeName !== undefined && { typeName }),
			...(members !== undefined && { members }),
			...(membersTruncated && { membersTruncated: true }),
		};
	}
	if (item.members !== undefined || item.membersTruncated !== undefined) invalid();
	return {
		...scalar(raw, meter),
		...(typeName !== undefined && { typeName }),
	};
}

function debugMember(raw: unknown, meter: WireMeter, depth = 0): VbaDebugMember {
	const item = fields(raw);
	const name = meter.text(item.name, 'A member name', 128);
	return { name, ...debugValue(raw, meter, depth) };
}

/** Checks the variables returned by `inspect`. */
export function debugMembers(value: unknown, meter: WireMeter): VbaDebugMember[] {
	return list(value, MAX_INSPECT_VARIABLES).map((item) => debugMember(item, meter, 0));
}

/** Checks an assignment statement sent to a paused frame. */
export function assignmentCode(value: unknown, meter: WireMeter): string {
	return meter.text(value, 'An assignment', MAX_ASSIGN_CHARS);
}

export function evaluation(raw: unknown, meter: WireMeter): VbaEvaluation {
	const item = fields(raw);
	return item.error === undefined
		? { value: debugValue(item.value, meter, 0) }
		: { error: evaluationError(item.error, meter) };
}

export function evaluations(value: unknown, meter: WireMeter): VbaEvaluation[] {
	return list(value, MAX_EVALUATIONS).map((raw) => evaluation(raw, meter));
}
