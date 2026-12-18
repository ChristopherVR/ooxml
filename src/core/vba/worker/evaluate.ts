/**
 * Evaluates watches, breakpoint conditions and Immediate lines that print in a paused frame. The interpreter cannot run code inside a frame
 * it has paused, so each expression is compiled into a program of its own, with the frame's
 * scalar locals as ByVal arguments and the project's constants beside it. That program has no
 * project procedures, host objects or dialogs: an expression cannot change the macro or
 * the document, and a call with side effects is refused rather than made. The language library
 * has the refusals it has in a macro.
 */
import type { VbaProgram } from 'vba-interpreter/exec';
import { createInterpreter } from 'vba-interpreter/interp';
import { parseExpression, parseModule } from 'vba-interpreter/lang';
import {
	EMPTY,
	NULL,
	vBool,
	vByte,
	vCur,
	vDate,
	vDbl,
	vDec,
	vErr,
	vInt,
	vLLng,
	vLng,
	vSng,
	vStr,
	type Value,
} from 'vba-interpreter/runtime';
import {
	EVALUATION_MILLIS,
	type VbaDebugFrame,
	type VbaDebugLocal,
	type VbaDebugValue,
	type VbaEvaluation,
	type VbaEvaluationError,
} from '../run/debug';
import type { VbaLoadRequest } from '../run/protocol';
import { VBA_NAME } from '../run/wire';
import type { prepareBasic } from './basic';
import { immediateLines } from './immediate';
import { namesIn, ProjectScope, type FrameScope } from './frame-scope';

/** The code holds no loop and calls no procedure: this is far more than its statements. */
const MAX_STEPS = 10_000;
/** Compiled expressions kept between pauses, oldest dropped first. */
const MAX_PROGRAMS = 128;
const MAX_TEXT = 256;

/** A value, a breakpoint's condition as `If` reads it, or Immediate lines that print. */
type Mode = 'value' | 'condition' | 'print';

interface Compiled {
	readonly program: VbaProgram;
	readonly procedure: string;
}

const failed = (
	reason: VbaEvaluationError['reason'],
	rest: Omit<VbaEvaluationError, 'reason'> = {},
): { error: VbaEvaluationError } => ({ error: { reason, ...rest } });

const syntax = (message?: string) =>
	failed('syntax', message ? { description: message.slice(0, 1024) } : {});

export class FrameEvaluator {
	readonly #scope: ProjectScope;
	readonly #programs = new Map<string, Compiled>();
	#deadline = 0;
	#write: ((text: string) => void) | undefined;

	constructor(
		readonly request: VbaLoadRequest,
		modules: ReturnType<typeof prepareBasic>,
		readonly isCancelled: () => boolean,
	) {
		this.#scope = new ProjectScope(modules, request.constants);
	}

	/** Evaluates each expression; together they may take {@link EVALUATION_MILLIS}. */
	async evaluate(code: readonly string[], frame: VbaDebugFrame): Promise<VbaEvaluation[]> {
		const deadline = Date.now() + EVALUATION_MILLIS;
		const results: VbaEvaluation[] = [];
		for (const expression of code) results.push(await this.#evaluate(expression, frame, deadline));
		return results;
	}

	/** Whether a breakpoint's condition holds, as `If` reads it, or why that is not known. */
	async test(condition: string, frame: VbaDebugFrame): Promise<boolean | VbaEvaluationError> {
		const deadline = Date.now() + EVALUATION_MILLIS;
		const { value, error } = await this.#evaluate(condition, frame, deadline, 'condition');
		return error ?? value?.value === true;
	}

	/** Runs Immediate code that only prints, sending its text to `write`. */
	async print(
		code: string,
		frame: VbaDebugFrame,
		write: (text: string) => void,
	): Promise<VbaEvaluation> {
		this.#write = write;
		return this.#evaluate(code, frame, Date.now() + EVALUATION_MILLIS, 'print');
	}

	async #evaluate(
		code: string,
		frame: VbaDebugFrame,
		deadline: number,
		mode: Mode = 'value',
	): Promise<VbaEvaluation> {
		if (Date.now() >= deadline) return failed('limit');
		try {
			const locals = frame.locals.filter((l) => !l.truncated && VBA_NAME.test(l.name));
			const compiled = this.#compile(code, frame, locals, mode);
			if ('error' in compiled) return compiled;
			this.#deadline = deadline;
			const result = await compiled.program.run(compiled.procedure, locals.map(valueOf));
			if (result.status === 'limit' || result.status === 'cancel') return failed('limit');
			if (result.error)
				return failed('runtime', {
					number: result.error.number,
					description: result.error.description.slice(0, 1024),
				});
			const value = result.value && describe(result.value);
			return value ? { value } : failed('type');
		} catch {
			// A parser limit: the expression nests too deep, for example.
			return syntax();
		}
	}

	#compile(
		code: string,
		frame: VbaDebugFrame,
		locals: readonly VbaDebugLocal[],
		mode: Mode,
	): Compiled | { error: VbaEvaluationError } {
		const scope = this.#scope.frame(frame);
		if (!scope) return syntax();
		const key = JSON.stringify([scope.key, locals.map((l) => l.name), mode, code]);
		const known = this.#programs.get(key);
		if (known) return known;
		const parsed = mode === 'print' ? printed(code) : expression(code);
		if ('error' in parsed) return parsed;
		const compiled = this.#build(code, parsed.names, scope, locals, mode);
		if ('error' in compiled) return compiled;
		if (this.#programs.size >= MAX_PROGRAMS) {
			const [oldest, dropped] = this.#programs.entries().next().value!;
			dropped.program.dispose();
			this.#programs.delete(oldest);
		}
		this.#programs.set(key, compiled);
		return compiled;
	}

	#build(
		code: string,
		names: readonly string[],
		scope: FrameScope,
		locals: readonly VbaDebugLocal[],
		mode: Mode,
	): Compiled | { error: VbaEvaluationError } {
		const taken = new Set(locals.map((l) => l.name.toLowerCase()));
		const resolved = scope.resolve(names, taken);
		if ('unavailable' in resolved) return failed('name', { name: resolved.unavailable });
		for (const name of names) taken.add(name.toLowerCase());
		let n = 1;
		while (taken.has(`ooevaluate${n}`)) n++;
		const name = `OoEvaluate${n}`;
		const source = [
			scope.module.source,
			`Public Function ${name}(${locals.map((l) => `ByVal ${l.name} As Variant`).join(', ')}) As Variant`,
			scope.constants,
			...(mode === 'print' ? immediateLines(code) : [`${name} = ${code}`]),
			// The line break above ends a comment in the expression.
			...(mode === 'condition' ? [`If ${name} Then ${name} = True Else ${name} = False`] : []),
			'End Function',
			'',
		].join('\r\n');
		const program = createInterpreter({
			modules: [{ ...scope.module, source }, ...resolved.modules],
			constants: this.request.constants,
			session: {
				projectName: this.request.projectName,
				debug: { print: (text) => this.#write?.(text) },
			},
			limits: { maxSteps: MAX_STEPS, maxMillis: EVALUATION_MILLIS, maxCallDepth: 8 },
			isCancelled: () => this.isCancelled() || Date.now() >= this.#deadline,
		});
		const problem = program.diagnostics.find((d) => d.severity === 'error');
		if (!problem) return { program, procedure: `${scope.module.name}.${name}` };
		program.dispose();
		return problem.code === 'variable-not-defined' || problem.code === 'sub-or-function-not-defined'
			? failed('name', { name: problem.message.split(': ').at(-1)!.slice(0, 255) })
			: syntax(problem.message);
	}
}

type Parsed = { readonly names: readonly string[] } | { readonly error: VbaEvaluationError };

function expression(code: string): Parsed {
	const { expression: root, diagnostics } = parseExpression(code);
	return diagnostics.length ? syntax(diagnostics[0]?.message) : { names: namesIn([root]) };
}

/** Only `Debug.Print`: an assignment or a call would change a copy, not the paused macro. */
function printed(code: string): Parsed {
	const source = `Sub P()\r\n${immediateLines(code).join('\r\n')}\r\nEnd Sub`;
	const { module, diagnostics } = parseModule(source, { moduleKind: 'standard' });
	const [procedure, ...rest] = module.members;
	if (
		rest.length ||
		module.directives.length ||
		procedure?.kind !== 'ProcedureDeclaration' ||
		procedure.body.some((s) => s.kind !== 'Print' || s.channel !== 'debug')
	)
		return failed('statement');
	return diagnostics.length ? syntax(diagnostics[0]?.message) : { names: namesIn(procedure.body) };
}

/** A snapshot's scalar as the value the variable holds. */
function valueOf({ vt, value, tailByte }: VbaDebugLocal): Value {
	const exact = () => BigInt(String(value).replace('.', ''));
	switch (vt) {
		case 1:
			return NULL;
		case 2:
			return vInt(Number(value));
		case 3:
			return vLng(Number(value));
		case 4:
			return vSng(Number(value));
		case 5:
			return vDbl(Number(value));
		case 6:
			return vCur(exact());
		case 7:
			return vDate(Number(value));
		case 8: {
			const text = vStr(String(value));
			return tailByte === undefined ? text : { ...text, tailByte };
		}
		case 10:
			return vErr(Number(value));
		case 11:
			return vBool(value === true);
		case 14:
			return vDec(exact(), String(value).split('.')[1]?.length ?? 0);
		case 17:
			return vByte(Number(value));
		case 20:
			return vLLng(exact());
		default:
			return EMPTY;
	}
}

function decimal(value: bigint, scale: number): string {
	const digits = (value < 0n ? -value : value).toString().padStart(scale + 1, '0');
	const at = digits.length - scale;
	return `${value < 0n ? '-' : ''}${digits.slice(0, at)}${scale ? `.${digits.slice(at)}` : ''}`;
}

/** A result as the snapshot writes a local; undefined for anything but a scalar. */
function describe(value: Value): VbaDebugValue | undefined {
	const { vt } = value;
	switch (value.vt) {
		case 0:
		case 1:
			return { vt, value: null };
		case 2:
		case 3:
		case 4:
		case 5:
		case 7:
		case 10:
		case 11:
		case 17:
			return { vt, value: value.v };
		case 6:
			return { vt, value: decimal(value.v, 4) };
		case 14:
			return { vt, value: decimal(value.v, value.s) };
		case 20:
			return { vt, value: decimal(value.v, 0) };
		case 8:
			if (value.v.length > MAX_TEXT)
				return { vt, value: value.v.slice(0, MAX_TEXT), truncated: true };
			return {
				vt,
				value: value.v,
				...('tailByte' in value &&
					typeof value.tailByte === 'number' && { tailByte: value.tailByte }),
			};
		default:
			return;
	}
}
