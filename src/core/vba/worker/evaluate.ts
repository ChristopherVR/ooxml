/**
 * Evaluates watches, breakpoint conditions and Immediate lines that print in a paused frame. The interpreter cannot run code inside a frame
 * it has paused, so each expression is compiled into a program of its own, with the
 * scalar locals it names as ByVal arguments of their declared types and the constants it needs
 * beside it. That program has no
 * project procedures, host objects or dialogs: an expression cannot change the macro or
 * the document, and a call with side effects is refused rather than made. The language library
 * has the refusals it has in a macro.
 */
import type { VbaProgram } from 'vba-interpreter/exec';
import { createInterpreter } from 'vba-interpreter/interp';
import { parseExpression, parseModule } from 'vba-interpreter/lang';
import {
	EVALUATION_MILLIS,
	type VbaDebugFrame,
	type VbaDebugLocal,
	type VbaEvaluation,
	type VbaEvaluationError,
} from '../run/debug';
import type { VbaLoadRequest } from '../run/protocol';
import { VBA_NAME } from '../run/wire';
import type { prepareBasic } from './basic';
import { immediateLines } from './immediate';
import { ProjectScope } from './frame-scope';
import { namesIn, type Path } from './project-constants';
import { describe, valueOf } from './snapshot-value';

/** The code holds no loop and calls no procedure: this is far more than its statements. */
const MAX_STEPS = 10_000;
/** Compiled expressions kept between pauses, oldest dropped first. */
const MAX_PROGRAMS = 128;
/** The source those may hold together; the newest is kept even when it alone is longer. */
const MAX_SOURCE = 2_000_000;

/** A value, a breakpoint's condition as `If` reads it, or Immediate lines that print. */
type Mode = 'value' | 'condition' | 'print';

interface Compiled {
	readonly program: VbaProgram;
	readonly procedure: string;
	/** The variables passed, by lower-case name, with the type each is declared as here. */
	readonly passed: ReadonlyMap<string, string>;
	readonly size: number;
}

type Failure = { readonly error: VbaEvaluationError };
type Locals = ReadonlyMap<string, VbaDebugLocal>;

const failed = (
	reason: VbaEvaluationError['reason'],
	rest: Omit<VbaEvaluationError, 'reason'> = {},
): { error: VbaEvaluationError } => ({ error: { reason, ...rest } });

const syntax = (message?: string) =>
	failed('syntax', message ? { description: message.slice(0, 1024) } : {});

export class FrameEvaluator {
	readonly #scope: ProjectScope;
	readonly #programs = new Map<string, Compiled>();
	#size = 0;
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
			const locals = new Map(
				frame.locals
					.filter((l) => !l.truncated && VBA_NAME.test(l.name))
					.map((l) => [l.name.toLowerCase(), l]),
			);
			const compiled = this.#compile(code, frame, locals, mode);
			if ('error' in compiled) return compiled;
			this.#deadline = deadline;
			const result = await compiled.program.run(
				compiled.procedure,
				Array.from(compiled.passed.keys(), (name) => valueOf(locals.get(name)!)),
			);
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

	#compile(code: string, frame: VbaDebugFrame, locals: Locals, mode: Mode): Compiled | Failure {
		const scope = this.#scope.frame(frame);
		if (!scope) return syntax();
		const key = JSON.stringify([scope.key, mode, code]);
		const known = this.#programs.get(key);
		const current = ([name, type]: readonly [string, string]) => {
			const local = locals.get(name);
			return local && scope.typeOf(local) === type;
		};
		if (known && [...known.passed].every(current)) return known;
		// A continuation, which a comment may hold too, would take in the line after the code.
		if (/(?:^|\s)_$/.test(code.trimEnd())) return syntax();
		const parsed = mode === 'print' ? printed(code) : expression(code);
		if ('error' in parsed) return parsed;
		const { names } = parsed;
		const resolved = scope.resolve(names, locals);
		if ('unavailable' in resolved) return failed('name', { name: resolved.unavailable });
		const { module, constants, modules, used } = resolved;
		const passed = new Map(
			Array.from(used, (name) => [name, scope.typeOf(locals.get(name)!)] as const),
		);
		const taken = new Set(names.flat().map((name) => name.toLowerCase()));
		let n = 1;
		while (taken.has(`ooevaluate${n}`) || module.source.toLowerCase().includes(`ooevaluate${n}`))
			n++;
		const name = `OoEvaluate${n}`;
		const parameters = Array.from(passed, ([local, type]) => `ByVal [${local}] As ${type}`);
		const source = [
			module.source,
			`Public Function ${name}(${wrapped(parameters)}) As Variant`,
			constants,
			...(mode === 'print' ? immediateLines(code) : [`${name} = _`, code]),
			// The line break above ends a comment in the expression.
			...(mode === 'condition' ? [`If ${name} Then ${name} = True Else ${name} = False`] : []),
			'End Function',
			'',
		].join('\r\n');
		const compiled = this.#build([{ ...module, source }, ...modules], `${module.name}.${name}`);
		if ('error' in compiled) return compiled;
		if (known) this.#drop(key, known);
		const size = modules.reduce((sum, m) => sum + m.source.length, source.length);
		for (const [oldest, dropped] of this.#programs) {
			if (this.#programs.size < MAX_PROGRAMS && this.#size + size <= MAX_SOURCE) break;
			this.#drop(oldest, dropped);
		}
		this.#size += size;
		const kept = { ...compiled, passed, size };
		this.#programs.set(key, kept);
		return kept;
	}

	#drop(key: string, { program, size }: Compiled) {
		program.dispose();
		this.#programs.delete(key);
		this.#size -= size;
	}

	#build(
		modules: VbaLoadRequest['modules'],
		procedure: string,
	): Pick<Compiled, 'program' | 'procedure'> | Failure {
		const program = createInterpreter({
			modules,
			constants: this.request.constants,
			session: {
				projectName: this.request.projectName,
				debug: { print: (text) => this.#write?.(text) },
			},
			limits: { maxSteps: MAX_STEPS, maxMillis: EVALUATION_MILLIS, maxCallDepth: 8 },
			isCancelled: () => this.isCancelled() || Date.now() >= this.#deadline,
		});
		const problem = program.diagnostics.find((d) => d.severity === 'error');
		if (!problem) return { program, procedure };
		program.dispose();
		return problem.code === 'variable-not-defined' || problem.code === 'sub-or-function-not-defined'
			? failed('name', { name: problem.message.split(': ').at(-1)!.slice(0, 255) })
			: syntax(problem.message);
	}
}

/** A parameter list over several lines: VBA takes at most 1023 characters in one. */
function wrapped(parameters: readonly string[]): string {
	let list = '';
	let column = 0;
	for (const parameter of parameters) {
		if (list) list += column + parameter.length > 700 ? ', _\r\n' : ', ';
		if (list.endsWith('\n')) column = 0;
		list += parameter;
		column += parameter.length + 2;
	}
	return list;
}

type Parsed = { readonly names: readonly Path[] } | Failure;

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
