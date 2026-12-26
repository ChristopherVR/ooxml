/**
 * The Worker's side of a macro session: it compiles the program the page loads with the VBA
 * interpreter (no `eval`), runs what the page asks, sends host member calls, MsgBox and InputBox
 * to the page, and streams Debug.Print. Every page message is checked first. Time spent waiting
 * for the user is not counted against `maxMillis`; the page's own deadline is the hard stop.
 */
import { refsOf, type VbaProgram, type VbaRunResult as InterpResult } from 'vba-interpreter/exec';
import {
	createInterpreter,
	type DebugInspector,
	type DebugMember,
	type DebugResult,
	type DebugValue,
	type HostEvent,
} from 'vba-interpreter/interp';
import { printValue, VbaAbort, VbaRuntimeError, type VbaObject } from 'vba-interpreter/runtime';
import {
	VBA_RUN_PROTOCOL,
	type VbaHostEvent,
	type VbaHostRequest,
	type VbaLoadRequest,
	type VbaPageMessage,
	type VbaRunResult,
	type VbaUiRequest,
	type VbaWorkerMessage,
} from '../run/protocol';
import { controlOwners } from '../run/control-owners';
import { formOwners } from '../run/form-owners';
import {
	isCommand,
	MAX_INSPECT_DEPTH,
	MAX_INSPECT_MEMBERS,
	MAX_INSPECT_VARIABLES,
	type VbaDebugMember,
	type VbaDebugPause,
	type VbaDebugSettings,
	type VbaDebugValue,
	type VbaEvaluation,
} from '../run/debug';
import { parsePageMessage } from '../run/validate';
import { VBA_NAME, type VbaWireValue } from '../run/wire';
import { immediateModule } from './immediate';
import { immediateState, liveImmediateCall, type ImmediateState } from './immediate-state';
import { ProxyTable } from './proxies';
import { toValue, toWire } from './values';
import { prepareBasic } from './basic';
import { FrameEvaluator } from './evaluate';
import { FormInitialize } from './form-initialize';
import { PausePolicy } from './pause-policy';
import { UnoStructs } from './uno-structs';

/** Where the session talks to the page: a Worker's global scope or a MessagePort. */
export interface VbaWorkerEndpoint {
	postMessage(message: VbaWorkerMessage): void;
	addEventListener(type: 'message', listener: (event: { data: unknown }) => void): void;
	start?(): void;
}

const MAX_TEXT = 64 * 1024;
/** What the controls of a UserForm raise here. */
const FORM_EVENTS = /^(?:Click|Change|SpinUp|SpinDown|Scroll)$/;

interface Loaded {
	readonly request: VbaLoadRequest;
	readonly program: ReturnType<typeof createInterpreter>;
	readonly objects: ProxyTable;
	readonly state?: ImmediateState;
	/** Only a project loaded for debugging. */
	readonly evaluator?: FrameEvaluator;
	/** Form modules by the id of the object they extend. */
	readonly forms: ReadonlyMap<string, string>;
}

class WorkerSession {
	readonly #records = new UnoStructs();
	readonly #events: VbaHostEvent[] = [];
	#eventCount = 0;
	#loaded: Loaded | undefined;
	#calls = new Map<
		number,
		{ resolve: (value: VbaWireValue | undefined) => void; reject: (error: unknown) => void }
	>();
	#nextCall = 1;
	#cancelled = false;
	#overTime = false;
	#runStart = 0;
	#waited = 0;
	#waitingSince: number | undefined;
	#debugRun: { id: number; settings: VbaDebugSettings; pause: boolean } | undefined;
	#paused: VbaDebugPause | undefined;
	#inspector: DebugInspector | undefined;
	#frameIndices: readonly number[] | undefined;
	#policy: PausePolicy | undefined;
	#debugChars = 0;
	#debugCut = false;
	/** Forms the loaded program has used since its last reset; true once they are initialized. */
	readonly #forms = new Map<string, boolean>();
	/** Where the program in progress records the forms it uses. */
	#using = this.#forms;
	/** Forms whose controls may hold what an unfinished Initialize gave them. */
	readonly #touched = new Set<string>();
	#initialize: FormInitialize | undefined;

	constructor(readonly endpoint: VbaWorkerEndpoint) {}

	async receive(data: unknown): Promise<void> {
		let message: VbaPageMessage;
		try {
			message = parsePageMessage(data);
		} catch (error) {
			this.#post({ type: 'fault', message: (error as Error).message.slice(0, MAX_TEXT) });
			return;
		}
		switch (message.type) {
			case 'reply': {
				const call = this.#calls.get(message.call);
				this.#calls.delete(message.call);
				if (!call) return;
				if (message.ok) {
					if (message.events?.length) {
						this.#eventCount += message.events.length;
						if (this.#eventCount > 4096 || this.#events.length + message.events.length > 256) {
							call.reject(new VbaAbort('limit', 'Too many document events.'));
							return;
						}
						this.#events.push(...message.events);
					}
					call.resolve(message.value);
				} else
					call.reject(
						new VbaRuntimeError(message.error.number, message.error.description || undefined),
					);
				return;
			}
			case 'break':
				if (this.#debugRun?.id === message.id) this.#debugRun.pause = true;
				return;
			case 'evaluate': {
				const frame = this.#paused?.stack[message.frame];
				const rawFrame = this.#frameIndices?.[message.frame];
				const evaluator = this.#loaded?.evaluator;
				const inspector = this.#inspector;
				const { code } = message;
				let results: VbaEvaluation[];
				if (!frame) {
					results = [];
				} else if (message.live && inspector && rawFrame !== undefined && !message.print) {
					results = [];
					for (const expr of code) {
						if (this.#cancelled || this.#inspector !== inspector) {
							results = [];
							break;
						}
						results.push(this.#toEvaluation(await inspector.evaluate(expr, rawFrame)));
					}
				} else if (!evaluator) {
					results = [];
				} else {
					results = message.print
						? [await evaluator.print(code.join('\n'), frame, (text) => this.#debug(text))]
						: await evaluator.evaluate(code, frame);
				}
				this.#post({ type: 'evaluated', id: message.id, results });
				return;
			}
			case 'inspect': {
				const rawFrame = this.#frameIndices?.[message.frame];
				const inspector = this.#inspector;
				const variables =
					rawFrame === undefined || !inspector
						? []
						: inspector
								.variables(rawFrame)
								.slice(0, MAX_INSPECT_VARIABLES)
								.map((member) => sanitizeDebugMember(member));
				this.#post({ type: 'inspected', id: message.id, variables });
				return;
			}
			case 'assign': {
				const rawFrame = this.#frameIndices?.[message.frame];
				const inspector = this.#inspector;
				const result =
					rawFrame === undefined || !inspector
						? undefined
						: this.#toEvaluation(await inspector.assign(message.statement, rawFrame));
				this.#post({ type: 'assigned', id: message.id, ...(result && { result }) });
				return;
			}
			case 'cancel':
				this.#cancelled = true;
				for (const call of this.#calls.values())
					call.reject(new VbaAbort('cancel', 'The run was cancelled'));
				this.#calls.clear();
				return;
			case 'load':
				return this.#load(message.id, message);
			case 'reset':
				await this.#loaded?.program.reset();
				this.#forms.clear();
				this.#post({ type: 'result', id: message.id, result: { status: 'completed', ok: true } });
				return;
			case 'run': {
				if (message.debug && !this.#loaded?.request.debugger) {
					this.#post({ type: 'fault', message: 'Debugger not enabled for this project.' });
					return;
				}
				if (message.debug) {
					this.#debugRun = { id: message.id, settings: message.debug, pause: false };
					const evaluator = this.#loaded?.evaluator;
					this.#policy =
						evaluator &&
						new PausePolicy(message.debug.breakpoints ?? [], (condition, frame) =>
							evaluator.test(condition, frame),
						);
				}
				try {
					await this.#run(message.id, (program, objects) =>
						program.run(
							message.procedure,
							message.args.map((arg) => toValue(arg, objects)),
						),
					);
				} finally {
					this.#debugRun = undefined;
					this.#policy = undefined;
				}
				return;
			}
			case 'event': {
				let refs: ReturnType<typeof refsOf> = [];
				return this.#run(
					message.id,
					(program, objects) => {
						refs = refsOf(message.args.map((arg) => toValue(arg, objects)));
						return program.fireEvent(message.object, message.event, refs);
					},
					(objects) => refs.map((ref) => toWire(ref.get(), objects)),
				);
			}
			case 'immediate':
				return this.#immediate(message.id, message.code);
		}
	}

	#post(message: VbaWorkerMessage): void {
		this.endpoint.postMessage(message);
	}

	#load(id: number, request: VbaLoadRequest): void {
		this.#loaded?.program.dispose();
		this.#loaded = undefined;
		this.#forms.clear();
		const objects = new ProxyTable(request.classes, (call) => this.#host(call));
		const modules = prepareBasic(request.modules);
		const owners = formOwners(request);
		const initialize = (this.#initialize = new FormInitialize(
			modules,
			request.lazyUserForms ? owners : new Map(),
			request.constants,
			(module, finished) => this.#initializing(module, finished),
		));
		this.#loaded = {
			...this.#loadProgram({ ...request, modules: initialize.modules }, objects),
			forms: new Map(Array.from(owners, ([module, id]) => [id, module])),
			...(request.debugger && {
				evaluator: new FrameEvaluator(request, modules, () => this.#cancelled),
			}),
		};
		const { program, state } = this.#loaded;
		this.#post({
			type: 'loaded',
			id,
			...(request.debugger && program.supportsDebugger ? { debugger: true as const } : {}),
			...(request.debugger && { evaluate: true as const }),
			...(request.debugger && program.supportsDebugger ? { inspect: true as const } : {}),
			modal: program.supportsHostEventContinuation,
			...(request.lazyUserForms && owners.size ? { lazyUserForms: true as const } : {}),
			diagnostics: program.diagnostics.map((d) => {
				const { line, column } = d.span.start;
				return {
					...initialize.original({ module: d.module, line, column }),
					message: initialize.text(d.message).slice(0, MAX_TEXT),
					code: d.code,
					severity: d.severity,
				};
			}),
			procedures: initialize
				.procedures(program.procedures())
				.filter((p) => p.module !== state?.module.name)
				.map((p) => ({
					module: p.module,
					name: p.name,
					kind: p.kind,
					isMacro: p.isMacro,
					...(p.macroName ? { macroName: p.macroName } : {}),
					canRun: p.canRun,
				})),
		});
	}

	#loadProgram(request: VbaLoadRequest, objects: ProxyTable): Omit<Loaded, 'forms'> {
		// The optional accessor is disposable. A project with incompatible names,
		// types or compile limits must still load exactly as supplied by its host.
		try {
			const state = immediateState(request.modules);
			if (state) {
				const program = this.#compile(request, [...request.modules, state.module], objects);
				if (
					!program.diagnostics.length &&
					program.procedures().some((p) => p.module === state.module.name && p.canRun)
				)
					return { request, program, objects, state };
				program.dispose();
			}
		} catch {
			// A parser limit here is independent of the original project.
		}
		return { request, objects, program: this.#compile(request, request.modules, objects) };
	}

	#compile(
		request: VbaLoadRequest,
		modules: VbaLoadRequest['modules'],
		objects: ProxyTable,
	): Loaded['program'] {
		const object = (wire: VbaLoadRequest['globals'][number]['object']) =>
			objects.proxy(wire) as VbaObject;
		const { limits } = request;
		const basic = request.modules.some((m) => m.dialect === 'basic');
		const globals = Object.fromEntries(request.globals.map((g) => [g.name, object(g.object)]));
		// Enum modules and the optional Immediate accessor are ordinary VBA.
		// Only an explicitly selected plain Basic module enables the local helper.
		if (basic && !request.globals.some((g) => g.name.toLowerCase() === 'createunostruct'))
			globals.CreateUnoStruct = this.#records.createUnoStruct;
		Object.assign(globals, this.#initialize?.globals);
		const forms = formOwners(request);
		return createInterpreter({
			...(request.debugger && {
				debugger: {
					settings: () => this.#debugRun?.settings,
					deferSynchronous: true,
					shouldPause: () => {
						if (!this.#debugRun?.pause) return false;
						this.#debugRun.pause = false;
						return true;
					},
					onPause: async (found, inspector) => {
						const policy = this.#policy;
						const initialize = this.#initialize!;
						// The statement after an added call is the one to show.
						if (initialize.isAdded(found.stack[0]!)) return 'stepInto';
						const frameIndices = found.stack.flatMap((frame, i) =>
							initialize.stack([frame]).length ? [i] : [],
						);
						const reported = {
							...found,
							stack: initialize.stack(found.stack),
							...(found.deferredFrom && {
								deferredFrom: initialize.original(found.deferredFrom),
							}),
						};
						const pause = policy ? await policy.decide(reported) : reported;
						if (this.#cancelled) return 'stop';
						if (typeof pause === 'string') return pause;
						// A cancellation must be observed by the interpreter's guard,
						// not converted into a failed debugger callback.
						this.#paused = pause;
						this.#inspector = inspector;
						this.#frameIndices = frameIndices;
						const answer = await this.#ui({ kind: 'debugger', pause })
							.catch((error: unknown) => {
								if (this.#cancelled) return undefined;
								throw error;
							})
							.finally(() => {
								this.#paused = undefined;
								this.#inspector = undefined;
								this.#frameIndices = undefined;
							});
						if (this.#cancelled) return 'stop';
						if (answer?.t !== 'string' || answer.tailByte !== undefined || !isCommand(answer.v))
							throw new VbaAbort('internal', 'Invalid debugger command.');
						return policy ? policy.resume(answer.v, pause) : answer.v;
					},
				},
			}),
			...(request.lazyUserForms && forms.size
				? {
						// A copy for the Immediate window shares the application's forms: it must not
						// initialize again what the loaded program already did.
						lazyUserForms: [...forms.keys()].filter((name) => !this.#forms.get(name)),
						unloadUserForm: async (module: string, form: VbaObject) => {
							const wire = objects.idOf(form);
							if (!wire?.id || wire.class !== 'UserForm' || forms.get(module) !== wire.id)
								throw new VbaRuntimeError(445);
							const result = await this.#request(
								{ kind: 'form-unload', module, object: wire.id },
								'ui',
							);
							if (result?.t !== 'boolean') throw new VbaRuntimeError(445);
							this.#using.delete(module);
							// Ignore notifications from the released instance. The interpreter
							// raises Deactivate itself when the host confirms it was visible.
							for (let i = this.#events.length - 1; i >= 0; i--)
								if (this.#events[i]!.module.toLowerCase() === module.toLowerCase())
									this.#events.splice(i, 1);
							return result.v;
						},
					}
				: {}),
			...(basic ? { dataStructs: this.#records.dataStructs } : {}),
			takeHostEvents: () =>
				this.#events.splice(0).map((e) => ({
					...(e.modal ? { next: this.#formEvents(request, e.module, forms) } : {}),
					...(e.prefix
						? { prefix: this.#control(request, e.module, forms, e.prefix, e.event) }
						: {}),
					module: e.module,
					event: e.event,
					args: e.args.map((a) => toValue(a, objects)),
				})),
			modules,
			globals,
			...(request.globalObject ? { globalObject: object(request.globalObject) } : {}),
			documentObjects: Object.fromEntries(
				request.documentObjects.map((d) => [d.module, object(d.object)]),
			),
			constants: request.constants,
			session: {
				projectName: request.projectName,
				ui: {
					msgBox: async (prompt, buttons, title) =>
						this.#ui({
							kind: 'msgbox',
							prompt: prompt.slice(0, MAX_TEXT),
							buttons: buttons >>> 0,
							title: title.slice(0, 1024),
						}).then((value) => (value?.t === 'integer' ? value.v : 0)),
					inputBox: async (prompt, title, defaultText) =>
						this.#ui({
							kind: 'inputbox',
							prompt: prompt.slice(0, MAX_TEXT),
							title: title.slice(0, 1024),
							default: defaultText.slice(0, MAX_TEXT),
						}).then((value) => (value?.t === 'string' ? value.v : null)),
				},
				debug: { print: (text) => this.#debug(text) },
			},
			limits: {
				maxSteps: limits.maxSteps,
				maxMillis: limits.maxWallMillis,
				maxCallDepth: limits.maxCallDepth,
			},
			isCancelled: () => this.#cancelled || this.#computeOver(),
			yieldMillis: 50,
		});
	}

	/** The control a host event names: one of a bound form, or one its document declared. */
	#control(
		request: VbaLoadRequest,
		module: string,
		forms: ReadonlyMap<string, string>,
		prefix: string,
		event: string,
	) {
		if (!forms.has(module)) {
			const controls = controlOwners(request).get(module);
			if (!controls) throw new VbaRuntimeError(445);
			const name = controls.get(prefix.toLowerCase());
			if (!name) throw new VbaRuntimeError(438);
			return name;
		}
		if (!FORM_EVENTS.test(event)) throw new VbaRuntimeError(438);
		const members = request.classes.find((c) => c.name === 'UserForm')?.members;
		if (!members?.some((m) => m.get && m.name.toLowerCase() === prefix.toLowerCase()))
			throw new VbaRuntimeError(438);
		return prefix;
	}

	/** A bound modal form accepts a control action or the exact host dismissal sentinel. */
	#formEvents(
		request: VbaLoadRequest,
		module: string,
		forms: ReadonlyMap<string, string>,
	): NonNullable<HostEvent['next']> {
		if (!forms.has(module)) throw new VbaRuntimeError(445);
		const next = async (): Promise<HostEvent | undefined> => {
			const value = await this.#ui({ kind: 'form', module });
			if (value?.t === 'empty') return undefined;
			if (value?.t !== 'string' || value.tailByte !== undefined) throw new VbaRuntimeError(445);
			// Each action of the user starts a new cascade; only a macro can make one endless.
			this.#eventCount = 1;
			if (request.lazyUserForms && value.v === 'UserForm_Deactivate')
				return { module, event: 'Deactivate', args: [], next };
			const match = /^(.{1,40})_(Click|Change|SpinUp|SpinDown|Scroll)$/.exec(value.v);
			if (!match || !VBA_NAME.test(match[1]!)) throw new VbaRuntimeError(445);
			const prefix = this.#control(request, module, forms, match[1]!, match[2]!);
			return { module, event: match[2]!, prefix, args: [], next };
		};
		return next;
	}

	/** Compute time of the run in progress (waits for the user excluded) is past `maxMillis`. */
	#computeOver(): boolean {
		const limit = this.#loaded?.request.limits.maxMillis;
		if (limit === undefined || this.#runStart === 0) return false;
		if ((this.#waitingSince ?? Date.now()) - this.#runStart - this.#waited <= limit) return false;
		this.#overTime = true;
		return true;
	}

	async #run(
		id: number,
		start: (program: VbaProgram, objects: ProxyTable) => Promise<InterpResult>,
		after?: (objects: ProxyTable) => VbaWireValue[],
		program?: VbaProgram,
	): Promise<void> {
		const loaded = this.#loaded;
		if (!loaded) {
			this.#post({
				type: 'result',
				id,
				result: {
					status: 'compile',
					ok: false,
					error: { number: 0, description: 'No program is loaded.' },
				},
			});
			return;
		}
		this.#begin();
		let result: VbaRunResult;
		let args: VbaWireValue[] | undefined;
		let released: string[] = [];
		this.#using = program ? new Map() : this.#forms;
		try {
			const active = program ?? loaded.program;
			const ended = await start(active, loaded.objects);
			released = this.#released(ended, !!program);
			result = this.#result(ended, loaded.objects);
			if (after) args = after(loaded.objects);
		} catch (error) {
			result = failure(error);
		} finally {
			this.#runStart = 0;
			this.#events.length = 0;
			this.#using = this.#forms;
		}
		this.#post({
			type: 'result',
			id,
			result,
			...(released.length ? { released } : {}),
			...(args ? { args } : {}),
		});
	}

	/** Forms the program will initialize again, whose controls must not keep what they held. */
	#released({ status }: InterpResult, copy: boolean): string[] {
		const gone: string[] = [];
		for (const [module, ready] of this.#using) {
			// The loaded program's own forms outlive the copy that used them.
			if (copy && this.#forms.get(module)) continue;
			// `End` drops every instance, and a copy is about to be dropped itself.
			if (ready && !copy && status !== 'end') continue;
			gone.push(module);
			this.#using.delete(module);
			this.#touched.delete(module);
		}
		return gone;
	}

	/** An unfinished Initialize runs again on the next use, which must find the design. */
	#initializing(module: string, finished: boolean): void {
		if (!finished && this.#touched.has(module)) this.#post({ type: 'form-failed', module });
		this.#touched.delete(module);
		this.#using.set(module, finished);
	}

	async #immediate(id: number, code: string): Promise<void> {
		const loaded = this.#loaded;
		if (!loaded) return this.#run(id, () => Promise.reject(new Error('No program is loaded.')));
		const module = immediateModule(code, loaded.request.modules);
		if ('error' in module) {
			this.#post({
				type: 'result',
				id,
				result: { status: 'compile', ok: false, error: { number: 0, description: module.error } },
			});
			return;
		}
		const call = liveImmediateCall(module.module, loaded.program, loaded.state);
		if (call) {
			return this.#run(id, async (program) => {
				const { value, ...result } = await program.run(call.name, call.args);
				if (call.print && result.ok && value !== undefined) this.#debug(printValue(value));
				return result;
			});
		}
		const program = this.#compile(
			loaded.request,
			[...loaded.request.modules, module.module],
			loaded.objects,
		);
		try {
			await this.#run(
				id,
				(p) => p.run(`${module.module.name}.${module.procedure}`),
				undefined,
				program,
			);
		} finally {
			program.dispose();
		}
	}

	#begin(): void {
		this.#records.begin();
		this.#eventCount = 0;
		this.#cancelled = false;
		this.#overTime = false;
		this.#runStart = Date.now();
		this.#waited = 0;
		this.#waitingSince = undefined;
		this.#debugChars = 0;
		this.#debugCut = false;
	}

	#result(result: InterpResult, objects: ProxyTable): VbaRunResult {
		if (result.status === 'cancel' && this.#overTime) {
			const limit = this.#loaded?.request.limits.maxMillis ?? 0;
			return {
				status: 'limit',
				ok: false,
				message: `Time limit exceeded (${limit} ms)`,
				...(result.steps === undefined ? {} : { steps: result.steps }),
			};
		}
		const error = result.error;
		const at = error?.module &&
			error.line !== undefined &&
			error.column !== undefined && {
				module: error.module,
				line: error.line,
				column: error.column,
			};
		return {
			status: result.status,
			ok: result.ok,
			...(result.value === undefined ? {} : { value: toWire(result.value, objects) }),
			...(result.message === undefined ? {} : { message: result.message.slice(0, MAX_TEXT) }),
			...(result.steps === undefined ? {} : { steps: result.steps }),
			...(error
				? {
						error: {
							number: error.number,
							description: this.#errorText(error.description),
							...(error.source ? { source: error.source.slice(0, 1024) } : {}),
							...(error.module ? { module: error.module } : {}),
							...(error.procedure ? { procedure: this.#errorText(error.procedure) } : {}),
							...(error.line === undefined ? {} : { line: error.line }),
							...(error.column === undefined ? {} : { column: error.column }),
							...(at && this.#initialize?.original(at)),
						},
					}
				: {}),
		};
	}

	#errorText(text: string): string {
		return (this.#initialize?.text(text) ?? text).slice(0, MAX_TEXT);
	}

	#toEvaluation(result: DebugResult): VbaEvaluation {
		if (result.ok) return { value: sanitizeDebugValue(result.result) };
		const description = this.#errorText(result.message).slice(0, 1024);
		if (result.number !== undefined)
			return { error: { reason: 'runtime', number: result.number, description } };
		return { error: { reason: 'syntax', description } };
	}

	#request(
		message: VbaHostRequest | VbaUiRequest,
		kind: 'host' | 'ui',
	): Promise<VbaWireValue | undefined> {
		if (this.#cancelled) return Promise.reject(new VbaAbort('cancel', 'The run was cancelled'));
		const call = this.#nextCall++;
		return new Promise((resolve, reject) => {
			this.#calls.set(call, { resolve, reject });
			this.#post({ type: kind, call, ...message } as VbaWorkerMessage);
		});
	}

	#host(request: VbaHostRequest): Promise<VbaWireValue | undefined> {
		const form = this.#loaded?.forms.get(request.object);
		// A form without an Initialize handler is ready at its first use.
		if (form && !this.#using.has(form)) this.#using.set(form, true);
		for (const [module, ready] of this.#using) if (!ready) this.#touched.add(module);
		return this.#request(request, 'host');
	}

	/** A dialog: the time it waits for the user does not count against the run. */
	async #ui(request: VbaUiRequest): Promise<VbaWireValue | undefined> {
		const since = Date.now();
		this.#waitingSince = since;
		try {
			return await this.#request(request, 'ui');
		} finally {
			this.#waitingSince = undefined;
			this.#waited += Date.now() - since;
		}
	}

	#debug(text: string): void {
		const max = this.#loaded?.request.limits.maxDebugChars ?? 0;
		if (this.#debugCut) return;
		if (this.#debugChars + text.length > max) {
			this.#debugCut = true;
			this.#post({ type: 'debug', text: '[Debug output past its limit was dropped.]' });
			return;
		}
		this.#debugChars += text.length;
		for (let at = 0; at < text.length || at === 0; at += MAX_TEXT)
			this.#post({ type: 'debug', text: text.slice(at, at + MAX_TEXT) });
	}
}

/** Bounds an inspector value to the protocol's depth, count and text limits. */
function sanitizeDebugValue(value: DebugValue, depth = 0): VbaDebugValue {
	const typeName = value.typeName ? value.typeName.slice(0, 128) : undefined;
	if (value.vt === 9 || value.vt === 36 || value.vt >= 8192) {
		const raw = value.members;
		const canExpand = raw !== undefined && depth < MAX_INSPECT_DEPTH;
		const members = canExpand
			? raw.slice(0, MAX_INSPECT_MEMBERS).map((m) => sanitizeDebugMember(m, depth + 1))
			: undefined;
		const membersTruncated =
			canExpand && (value.membersTruncated || raw.length > MAX_INSPECT_MEMBERS) ? true : undefined;
		return {
			vt: value.vt,
			value: null,
			...(typeName !== undefined && { typeName }),
			...(members !== undefined && { members }),
			...(membersTruncated && { membersTruncated }),
		};
	}
	if (value.vt === 8 && typeof value.value === 'string' && value.value.length > 256) {
		return {
			vt: 8,
			value: value.value.slice(0, 256),
			truncated: true,
			...(typeName !== undefined && { typeName }),
		};
	}
	return {
		vt: value.vt,
		value: value.value,
		...(value.tailByte !== undefined && !value.truncated && { tailByte: value.tailByte }),
		...(value.truncated && { truncated: true }),
		...(typeName !== undefined && { typeName }),
	};
}

function sanitizeDebugMember(member: DebugMember, depth = 0): VbaDebugMember {
	return {
		name: member.name.slice(0, 128),
		...sanitizeDebugValue(member, depth),
	};
}

/** An exception that escaped the interpreter: reported as a run-time error, never a crash. */
function failure(error: unknown): VbaRunResult {
	if (error instanceof VbaRuntimeError)
		return {
			status: 'runtime',
			ok: false,
			error: { number: error.number, description: error.description.slice(0, MAX_TEXT) },
		};
	return { status: 'runtime', ok: false, error: { number: 51, description: 'Internal error' } };
}

/** Starts a session on `endpoint` and tells the page it is ready. */
export function startVbaWorker(endpoint: VbaWorkerEndpoint): void {
	const session = new WorkerSession(endpoint);
	endpoint.addEventListener('message', (event) => {
		void session.receive(event.data).catch(() => {
			endpoint.postMessage({
				type: 'fault',
				message: 'The macro Worker could not complete the request.',
			});
		});
	});
	endpoint.start?.();
	endpoint.postMessage({ type: 'ready', protocol: VBA_RUN_PROTOCOL });
}
