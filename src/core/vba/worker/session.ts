/**
 * The Worker's side of a macro session: it compiles the program the page loads with the VBA
 * interpreter (no `eval`), runs what the page asks, sends host member calls, MsgBox and InputBox
 * to the page, and streams Debug.Print. Every page message is checked first. Time spent waiting
 * for the user is not counted against `maxMillis`; the page's own deadline is the hard stop.
 */
import { refsOf, type VbaProgram, type VbaRunResult as InterpResult } from 'vba-interpreter/exec';
import { createInterpreter } from 'vba-interpreter/interp';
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
import { parsePageMessage } from '../run/validate';
import { VBA_NAME, type VbaWireValue } from '../run/wire';
import { immediateModule } from './immediate';
import { immediateState, liveImmediateCall, type ImmediateState } from './immediate-state';
import { ProxyTable } from './proxies';
import { toValue, toWire } from './values';

/** Where the session talks to the page: a Worker's global scope or a MessagePort. */
export interface VbaWorkerEndpoint {
	postMessage(message: VbaWorkerMessage): void;
	addEventListener(type: 'message', listener: (event: { data: unknown }) => void): void;
	start?(): void;
}

const MAX_TEXT = 64 * 1024;

interface Loaded {
	readonly request: VbaLoadRequest;
	readonly program: VbaProgram;
	readonly objects: ProxyTable;
	readonly state?: ImmediateState;
}

interface ControlEvent {
	readonly module: string;
	readonly event: string;
	readonly prefix: string;
	readonly args: [];
	readonly next: () => Promise<ControlEvent | undefined>;
}

class WorkerSession {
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
	#debugChars = 0;
	#debugCut = false;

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
				this.#post({ type: 'result', id: message.id, result: { status: 'completed', ok: true } });
				return;
			case 'run':
				return this.#run(message.id, (program, objects) =>
					program.run(
						message.procedure,
						message.args.map((arg) => toValue(arg, objects)),
					),
				);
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
		const objects = new ProxyTable(request.classes, (call) => this.#host(call));
		this.#loaded = this.#loadProgram(request, objects);
		const { program, state } = this.#loaded;
		this.#post({
			type: 'loaded',
			id,
			...('supportsHostEventContinuation' in program &&
			program.supportsHostEventContinuation === true
				? { modal: true as const }
				: {}),
			diagnostics: program.diagnostics.map((d) => ({
				module: d.module,
				message: d.message.slice(0, MAX_TEXT),
				code: d.code,
				severity: d.severity,
				line: d.span.start.line,
				column: d.span.start.column,
			})),
			procedures: program
				.procedures()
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

	#loadProgram(request: VbaLoadRequest, objects: ProxyTable): Loaded {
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
	): VbaProgram {
		const object = (wire: VbaLoadRequest['globals'][number]['object']) =>
			objects.proxy(wire) as VbaObject;
		const { limits } = request;
		const notifications = {
			takeHostEvents: () =>
				this.#events.splice(0).map((e) => ({
					...(e.modal ? { next: this.#formEvents(request, e.module) } : {}),
					module: e.module,
					event: e.event,
					args: e.args.map((a) => toValue(a, objects)),
				})),
		};
		return createInterpreter({
			...notifications,
			modules,
			globals: Object.fromEntries(request.globals.map((g) => [g.name, object(g.object)])),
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

	/** Only a bound UserForm can request actions, and only named control events are valid. */
	#formEvents(request: VbaLoadRequest, module: string): ControlEvent['next'] {
		const owner = request.documentObjects.find((d) => d.module === module);
		if (!owner?.object.id || owner.object.class !== 'UserForm') throw new VbaRuntimeError(445);
		const members = request.classes.find((c) => c.name === 'UserForm')?.members;
		const next = async (): Promise<ControlEvent | undefined> => {
			const value = await this.#ui({ kind: 'form', module });
			if (value?.t === 'empty') return undefined;
			const match = value?.t === 'string' && /^(.{1,40})_(Click|Change)$/.exec(value.v);
			if (!match || !VBA_NAME.test(match[1]!)) throw new VbaRuntimeError(445);
			const prefix = match[1]!;
			if (!members?.some((m) => m.get && m.name.toLowerCase() === prefix.toLowerCase()))
				throw new VbaRuntimeError(438);
			if (++this.#eventCount > 4096) throw new VbaAbort('limit', 'Too many document events.');
			return { module, event: match[2]!, prefix, args: [], next };
		};
		return next;
	}

	/** Compute time of the run in progress (waits for the user excluded) is past `maxMillis`. */
	#computeOver(): boolean {
		const limit = this.#loaded?.request.limits.maxMillis;
		if (limit === undefined || this.#runStart === 0) return false;
		if (Date.now() - this.#runStart - this.#waited <= limit) return false;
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
		try {
			const active = program ?? loaded.program;
			result = this.#result(await start(active, loaded.objects), loaded.objects);
			// Releases before the statement hook leave events queued. Deliver them
			// serially once the caller returns. Never await a queued run inside a host call.
			while (result.ok && this.#events.length) {
				if ((result.steps ?? 0) >= loaded.request.limits.maxSteps) {
					result = {
						status: 'limit',
						ok: false,
						message: 'Document events exceeded the step limit.',
						steps: result.steps ?? 0,
					};
					break;
				}
				const event = this.#events.shift()!;
				const refs = refsOf(event.args.map((a) => toValue(a, loaded.objects)));
				const handled = this.#result(
					await active.fireEvent(event.module, event.event, refs),
					loaded.objects,
				);
				const steps = (result.steps ?? 0) + (handled.steps ?? 0);
				result =
					steps > loaded.request.limits.maxSteps
						? {
								status: 'limit',
								ok: false,
								message: 'Document events exceeded the step limit.',
								steps,
							}
						: { ...(handled.ok ? result : handled), steps };
			}
			if (after) args = after(loaded.objects);
		} catch (error) {
			result = failure(error);
		} finally {
			this.#runStart = 0;
			this.#events.length = 0;
		}
		this.#post({ type: 'result', id, result, ...(args ? { args } : {}) });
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
		this.#eventCount = 0;
		this.#cancelled = false;
		this.#overTime = false;
		this.#runStart = Date.now();
		this.#waited = 0;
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
							description: error.description.slice(0, MAX_TEXT),
							...(error.source ? { source: error.source.slice(0, 1024) } : {}),
							...(error.module ? { module: error.module } : {}),
							...(error.procedure ? { procedure: error.procedure } : {}),
							...(error.line === undefined ? {} : { line: error.line }),
							...(error.column === undefined ? {} : { column: error.column }),
						},
					}
				: {}),
		};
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
		return this.#request(request, 'host');
	}

	/** A dialog: the time it waits for the user does not count against the run. */
	async #ui(request: VbaUiRequest): Promise<VbaWireValue | undefined> {
		const since = Date.now();
		try {
			return await this.#request(request, 'ui');
		} finally {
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
