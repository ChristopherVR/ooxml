/**
 * `VbaRunner`: the page's side of a macro session. It starts a Worker through the host's channel
 * factory (in a browser, `ooxml-ui/vba/host` makes one inside a sandboxed frame), loads the
 * program, runs procedures and events one at a time, answers the Worker's host object and dialog
 * requests, and enforces the run limits as a backstop: a run that computes past `maxMillis`
 * (waits for the user not counted) by `graceMillis`, or does not stop within `graceMillis` of a
 * cancel, has its Worker stopped; the next run starts a fresh one. DOM-free.
 */
import { Deadline, SYSTEM_TIMERS, type VbaTimers } from './deadline';
import {
	debugSettings,
	EVALUATION_MILLIS,
	isCommand,
	MAX_ASSIGN_CHARS,
	MAX_EVALUATION_CHARS,
	MAX_EVALUATIONS,
	type VbaDebugMember,
	type VbaDebugSettings,
	type VbaEvaluation,
	type VbaPauseHandler,
} from './debug';
import { controlOwners, VBA_CONTROL_EVENTS } from './control-owners';
import { formOwners } from './form-owners';
import { releaseForm, unloadForm } from './form-unload';
import { VbaHostError, type VbaHostObjects } from './host-objects';
import type { ModalForm } from './modal-form';
import {
	DEFAULT_VBA_RUN_LIMITS,
	VBA_RUN_PROTOCOL,
	type VbaControlEventName,
	type VbaDocumentObject,
	type VbaLoadRequest,
	type VbaPageMessage,
	type VbaRunDiagnostic,
	type VbaRunLimits,
	type VbaRunModule,
	type VbaRunProcedure,
	type VbaRunResult,
	type VbaUiRequest,
	type VbaWorkerMessage,
} from './protocol';
import { parseWorkerMessage } from './validate';
import { VbaProtocolError, type VbaWireObject, type VbaWireValue } from './wire';

/** A Worker as the runner talks to it (`postMessage`, its messages, and a way to stop it). */
export interface VbaWorkerChannel {
	postMessage(message: VbaPageMessage): void;
	/** Calls `listener` with each message the Worker sends; returns the function that stops. */
	onMessage(listener: (data: unknown) => void): () => void;
	/** Stops the Worker at once (in a sandbox, removes its frame). */
	terminate(): void;
}

/**
 * MsgBox and InputBox, as the page shows them. `signal` aborts when the run ends without an
 * answer (cancelled or stopped): close the dialog then.
 */
export interface VbaRunUi {
	/** Returns the VbMsgBoxResult of the button pressed (1 OK, 2 Cancel, 6 Yes, 7 No). */
	msgBox(
		prompt: string,
		buttons: number,
		title: string,
		signal: AbortSignal,
	): number | Promise<number>;
	/** Returns the text entered, or null for Cancel. */
	inputBox(
		prompt: string,
		title: string,
		defaultText: string,
		signal: AbortSignal,
	): string | null | Promise<string | null>;
}

export interface VbaRunnerOptions {
	/** Starts a new Worker (the first run, and after one was stopped). */
	readonly start: () => VbaWorkerChannel | Promise<VbaWorkerChannel>;
	/** The host objects macros may reach; none when omitted. */
	readonly objects?: VbaHostObjects;
	/** MsgBox and InputBox; without it both raise error 445 in the macro. */
	readonly ui?: VbaRunUi;
	/**
	 * Called before each host request and after it, before the macro goes on: a host whose document
	 * raised events in another project returns when their handlers have ended. The run's time limit
	 * waits meanwhile.
	 */
	readonly settle?: () => Promise<void> | undefined;
	/**
	 * Asked before each host request and dialog of a run: false stops the Worker, and the request does
	 * nothing. For a host whose permission to run macros can end while one runs.
	 */
	readonly allowed?: () => boolean;
	/** Debug.Print lines (the Immediate window). */
	readonly debug?: (text: string) => void;
	/** Explicit debug runs only. Close the debugger when the signal aborts. */
	readonly onPause?: VbaPauseHandler;
	readonly limits?: Partial<VbaRunLimits>;
	/** For tests: the clock and timers. */
	readonly timers?: VbaTimers;
}

/** The program a runner loads: the project's modules and the host's objects. */
export interface VbaRunProgram {
	readonly modules: readonly VbaRunModule[];
	readonly globals?: readonly { readonly name: string; readonly object: VbaWireObject }[];
	readonly globalObject?: VbaWireObject;
	readonly documentObjects?: readonly VbaDocumentObject[];
	readonly constants?: Readonly<Record<string, number | string | boolean>>;
	readonly projectName?: string;
}

export interface VbaLoadResult {
	/** Both sides support per-run debugger settings. */
	readonly debugger?: true;
	/** Expressions can be evaluated while a debugging run is paused. */
	readonly evaluate?: true;
	/** Variables can be expanded and edited while a debugging run is paused. */
	readonly inspect?: true;
	/** Supports deferred UserForm initialization and guarded Unload. */
	readonly lazyUserForms?: true;
	/** Whether the interpreter can suspend Show while running form handlers. */
	readonly modal?: true;
	readonly diagnostics: readonly VbaRunDiagnostic[];
	readonly procedures: readonly VbaRunProcedure[];
}

type Answer = Extract<VbaWorkerMessage, { type: 'loaded' | 'result' }>;

/** The Worker was stopped while a request waited on it. */
class StoppedError extends Error {
	override readonly name = 'StoppedError';
}

const NOT_ALLOWED = 'Macros may no longer run here.';
const TIME_LIMIT = 'The macro ran past its time limit and was stopped.';

export class VbaRunner {
	readonly limits: VbaRunLimits;
	readonly #options: VbaRunnerOptions;
	readonly #deadline: Deadline;
	readonly #wallDeadline: Deadline;
	readonly #evaluationDeadline: Deadline;
	#channel: VbaWorkerChannel | undefined;
	#unsubscribe: (() => void) | undefined;
	#program: VbaLoadRequest | undefined;
	#loaded: VbaLoadResult | undefined;
	#loadsPending = 0;
	#modal: ModalForm | undefined;
	#forms: ReadonlyMap<string, string> = new Map();
	#queue: Promise<unknown> = Promise.resolve();
	#next = 1;
	readonly #pending = new Map<
		number,
		{ resolve: (m: Answer) => void; reject: (e: unknown) => void }
	>();
	#ready: { resolve: () => void; reject: (e: unknown) => void } | undefined;
	/** Aborted when the run in progress ends: open dialogs close. */
	#runEnded = new AbortController();
	#running = false;
	#debugRun: number | undefined;
	#answering = false;
	/** Identifies the pause in progress, so a late request never reads another one. */
	#paused: object | undefined;
	#evaluations: Promise<unknown> = Promise.resolve();
	#inspection:
		| {
				readonly id: number;
				readonly kind: 'evaluated';
				readonly resolve: (results: readonly VbaEvaluation[] | undefined) => void;
		  }
		| {
				readonly id: number;
				readonly kind: 'inspected';
				readonly resolve: (variables: readonly VbaDebugMember[] | undefined) => void;
		  }
		| {
				readonly id: number;
				readonly kind: 'assigned';
				readonly resolve: (result: VbaEvaluation | undefined) => void;
		  }
		| undefined;
	#disposed = false;

	constructor(options: VbaRunnerOptions) {
		this.#options = options;
		this.limits = { ...DEFAULT_VBA_RUN_LIMITS, ...options.limits };
		const timers = options.timers ?? SYSTEM_TIMERS;
		this.#deadline = new Deadline(timers, (reason) => this.#stop(reason));
		this.#wallDeadline = new Deadline(timers, (reason) => this.#stop(reason));
		this.#evaluationDeadline = new Deadline(timers, (reason) => this.#stop(reason));
	}

	/** True while a run, event or Immediate statement is in progress. */
	get busy(): boolean {
		return this.#pending.size > 0;
	}

	/** A macro is currently calling back into its host or waiting for a dialog. */
	get handlingRequest(): boolean {
		return this.#answering;
	}

	/** UI callbacks captured for a previous project must not enter a new one. */
	isLoaded(result: VbaLoadResult): boolean {
		return !this.#disposed && !this.#loadsPending && this.#loaded === result;
	}

	/** Compiles a program; later runs use it (a stopped Worker loads it again on its own). */
	load(program: VbaRunProgram): Promise<VbaLoadResult> {
		// Host enums belong to the running project only. Keep the user's source,
		// procedure line numbers and on-disk modules unchanged.
		let modules = program.modules;
		const source = this.#options.objects?.enumSource();
		if (source) {
			const taken = new Set(modules.map((m) => m.name.toLowerCase()));
			let i = 1;
			while (taken.has(`ooenums${i}`)) i++;
			modules = [...modules, { name: `OoEnums${i}`, kind: 'standard', source }];
		}
		const classes = this.#options.objects?.classes() ?? [];
		const documents = program.documentObjects ?? [];
		// Only the names that can have events: a file cannot fail the load with the rest.
		const owned = new Map(
			[...controlOwners({ modules, classes, documentObjects: documents })].map(
				([module, names]) => [module.toLowerCase(), [...names.values()]] as const,
			),
		);
		const request: VbaLoadRequest = {
			...(this.#options.onPause && { debugger: true }),
			modules,
			classes,
			globals: program.globals ?? [],
			...(program.globalObject ? { globalObject: program.globalObject } : {}),
			documentObjects: documents.map(({ module, object }) => {
				const controls = owned.get(module.toLowerCase());
				return { module, object, ...(controls ? { controls } : {}) };
			}),
			constants: program.constants ?? {},
			projectName: program.projectName ?? 'VBAProject',
			limits: this.limits,
		};
		this.#loadsPending++;
		if (this.#modal || this.#debugRun !== undefined) this.cancel();
		return this.#serial(async () => {
			this.#forms = formOwners(request);
			this.#program = this.#forms.size ? { ...request, lazyUserForms: true } : request;
			this.#loaded = undefined;
			this.#options.objects?.mark();
			return this.#ensureLoaded();
		}).finally(() => {
			this.#loadsPending--;
		});
	}

	/** Runs a procedure with ByVal arguments. Basic modules may include their library name. */
	run(
		procedure: string,
		args: readonly VbaWireValue[] = [],
		settings?: VbaDebugSettings,
	): Promise<VbaRunResult> {
		// Snapshot the caller's points before a queued run waits on its predecessor.
		const debug = settings === undefined ? undefined : debugSettings(settings);
		return this.#serial(async () => {
			const last = procedure.lastIndexOf('.');
			if (last !== procedure.indexOf('.')) {
				const qualified = procedure.slice(0, last).toLowerCase();
				if (
					!this.#program?.modules.some(
						(m) => m.basicLibrary && (m.basicLibrary + '.' + m.name).toLowerCase() === qualified,
					)
				)
					throw new VbaProtocolError('The requested Basic module is not loaded in that library.');
				procedure = procedure.slice(procedure.indexOf('.') + 1);
			}
			const answer = await this.#loadedThen({
				type: 'run',
				id: this.#next++,
				procedure,
				args,
				...(debug && { debug }),
			});
			return answer.result;
		});
	}

	/** Request a break at the next statement of this debugging run only. */
	pause(): boolean {
		if (
			!this.#channel ||
			!this.#running ||
			this.#debugRun === undefined ||
			this.#answering ||
			this.#runEnded.signal.aborted
		)
			return false;
		this.#channel.postMessage({ type: 'break', id: this.#debugRun });
		return true;
	}

	/**
	 * Evaluates expressions in a frame of the paused debugging run (0 is the innermost). By
	 * default they see copies of the frame's scalar variables and the project's constants, in an
	 * interpreter of their own with no procedures, host objects or dialogs, so they change nothing.
	 * Pass `{ live: true }` to evaluate in the live paused frame via the interpreter inspector
	 * (module variables, arrays, UDTs, objects). Undefined when the run is not paused, goes on
	 * meanwhile, or its Worker cannot evaluate.
	 */
	evaluate(
		code: readonly string[],
		frame = 0,
		options?: { readonly live?: boolean },
	): Promise<readonly VbaEvaluation[] | undefined> {
		return this.#evaluate(code, frame, false, options?.live === true);
	}

	#evaluate(
		code: readonly string[],
		frame: number,
		print: boolean,
		live = false,
	): Promise<readonly VbaEvaluation[] | undefined> {
		// The Worker treats a request past its bounds as a fault, which would end the run.
		if (code.length > MAX_EVALUATIONS || code.some((text) => text.length > MAX_EVALUATION_CHARS))
			return Promise.resolve(code.map(() => ({ error: { reason: 'syntax' } })));
		if (!Number.isSafeInteger(frame) || frame < 0 || frame > 31) return Promise.resolve(undefined);
		const paused = this.#paused;
		const next = this.#evaluations.then(async () => {
			const channel = this.#channel;
			if (!channel || !paused || paused !== this.#paused || !this.#loaded?.evaluate) return;
			const id = this.#next++;
			// The run's own deadline is held during a pause.
			this.#evaluationDeadline.start(
				EVALUATION_MILLIS + this.limits.graceMillis,
				'An expression did not finish, so the macro was stopped.',
			);
			return new Promise<readonly VbaEvaluation[] | undefined>((resolve, reject) => {
				this.#inspection = { id, kind: 'evaluated', resolve };
				try {
					channel.postMessage({
						type: 'evaluate',
						id,
						frame,
						code,
						...(print && { print: true as const }),
						...(live && { live: true as const }),
					});
				} catch (error) {
					this.#endInspection();
					reject(error);
				}
			});
		});
		this.#evaluations = next.catch(() => undefined);
		return next;
	}

	/**
	 * Immediate lines that print (`?n + 1`) in a frame of the paused run, under the rules of
	 * `evaluate`. The text goes to `debug`; the answer holds only an error. Undefined as there.
	 */
	async print(code: string, frame = 0): Promise<VbaEvaluation | undefined> {
		return (await this.#evaluate([code], frame, true))?.[0];
	}

	/**
	 * Reads all variables of a paused frame (0 is the innermost), with one level of container
	 * members for arrays, UDTs and class instances. Runs no macro or host code. Undefined when
	 * the run is not paused, goes on meanwhile, or its Worker cannot inspect.
	 */
	inspectVariables(frame = 0): Promise<readonly VbaDebugMember[] | undefined> {
		if (!Number.isSafeInteger(frame) || frame < 0 || frame > 31) return Promise.resolve(undefined);
		const paused = this.#paused;
		const next = this.#evaluations.then(async () => {
			const channel = this.#channel;
			if (!channel || !paused || paused !== this.#paused || !this.#loaded?.inspect) return;
			const id = this.#next++;
			this.#evaluationDeadline.start(
				EVALUATION_MILLIS + this.limits.graceMillis,
				'Inspecting variables did not finish, so the macro was stopped.',
			);
			return new Promise<readonly VbaDebugMember[] | undefined>((resolve, reject) => {
				this.#inspection = { id, kind: 'inspected', resolve };
				try {
					channel.postMessage({ type: 'inspect', id, frame });
				} catch (error) {
					this.#endInspection();
					reject(error);
				}
			});
		});
		this.#evaluations = next.catch(() => undefined);
		return next;
	}

	/**
	 * Runs one assignment statement in a paused frame (`x = 5`, `Set o = Nothing`, `a(1) = 9`).
	 * Undefined when the run is not paused, goes on meanwhile, or its Worker cannot inspect.
	 */
	assignPaused(statement: string, frame = 0): Promise<VbaEvaluation | undefined> {
		if (statement.length > MAX_ASSIGN_CHARS)
			return Promise.resolve({ error: { reason: 'syntax' } });
		if (!Number.isSafeInteger(frame) || frame < 0 || frame > 31) return Promise.resolve(undefined);
		const paused = this.#paused;
		const next = this.#evaluations.then(async () => {
			const channel = this.#channel;
			if (!channel || !paused || paused !== this.#paused || !this.#loaded?.inspect) return;
			const id = this.#next++;
			this.#evaluationDeadline.start(
				EVALUATION_MILLIS + this.limits.graceMillis,
				'An assignment did not finish, so the macro was stopped.',
			);
			return new Promise<VbaEvaluation | undefined>((resolve, reject) => {
				this.#inspection = { id, kind: 'assigned', resolve };
				try {
					channel.postMessage({ type: 'assign', id, frame, statement });
				} catch (error) {
					this.#endInspection();
					reject(error);
				}
			});
		});
		this.#evaluations = next.catch(() => undefined);
		return next;
	}

	#endInspection(): void {
		this.#evaluationDeadline.clear();
		this.#inspection?.resolve(undefined);
		this.#inspection = undefined;
	}

	/** Runs a document module's event handler (`ThisWorkbook`, `Open`); a missing one is no error. */
	fireEvent(
		object: string,
		event: string,
		args: readonly VbaWireValue[] = [],
	): Promise<VbaRunResult & { readonly args: readonly VbaWireValue[] }> {
		return this.#serial(async () => {
			const answer = await this.#loadedThen({
				type: 'event',
				id: this.#next++,
				object,
				event,
				args,
			});
			return { ...answer.result, args: answer.args ?? args };
		});
	}

	/**
	 * The user acted on a control that `documentObjects` declared: runs its handler in that module, if
	 * there is one. The caller checks that the user did act (`Event.isTrusted`).
	 */
	fireControl(module: string, control: string, event: VbaControlEventName): Promise<VbaRunResult> {
		return this.#serial(async () => {
			const nothing: VbaRunResult = { status: 'completed', ok: true };
			const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();
			const owner = this.#program?.documentObjects.find((d) => same(d.module, module));
			const name = owner?.controls?.find((each) => same(each, control));
			if (!owner || !name || !VBA_CONTROL_EVENTS.includes(event)) return nothing;
			const handler = `${name}_${event}`;
			// A stopped Worker took the list of procedures along. One that does not start reports below.
			await this.#ensureLoaded().catch(() => undefined);
			if (
				this.#loaded &&
				!this.#loaded.procedures.some((p) => same(p.module, owner.module) && same(p.name, handler))
			)
				return nothing;
			const answer = await this.#loadedThen({
				type: 'run',
				id: this.#next++,
				procedure: `${owner.module}.${handler}`,
				args: [],
			});
			return answer.result;
		});
	}

	/**
	 * Direct calls to public standard-module procedures with literal arguments and simple
	 * public scalar reads and writes use the loaded session. More complex statements run
	 * in a fresh copy of the project. `?expr` prints a value.
	 */
	immediate(code: string): Promise<VbaRunResult> {
		return this.#serial(
			async () => (await this.#loadedThen({ type: 'immediate', id: this.#next++, code })).result,
		);
	}

	/** Only a Show dispatched in this run may open a modal dialog. */
	showModal(form: ModalForm, owner: VbaWireObject, signal?: AbortSignal): void {
		if (
			!this.#options.objects ||
			!this.#loaded?.modal ||
			signal !== this.#runEnded.signal ||
			signal.aborted ||
			!this.#running ||
			!this.#answering
		)
			throw new VbaHostError(445);
		if (
			!this.#program?.documentObjects.some(
				(d) =>
					d.module === form.module && d.object.id === owner.id && d.object.class === 'UserForm',
			)
		)
			throw new VbaHostError(424);
		if (this.#modal) throw new VbaHostError(400);
		this.#options.objects.activateModal(form.module);
		this.#modal = form;
	}

	#finishModal(result: VbaRunResult): void {
		const form = this.#modal;
		this.#modal = undefined;
		// A renderer failure while dismissing a cancelled dialog must not block teardown.
		try {
			form?.finish(result);
		} catch {
			// The run has already ended.
		}
	}

	/** The VBA editor's Reset: module variables start over. */
	reset(): Promise<void> {
		if (this.#modal || this.#debugRun !== undefined) this.cancel();
		return this.#serial(async () => {
			if (this.#channel && this.#loaded) await this.#timed({ type: 'reset', id: this.#next++ });
			this.#releaseForms();
		});
	}

	/** Returns forms the program dropped to their design; all of them when none are named. */
	#releaseForms(names: readonly string[] = [...this.#forms.keys()], hide = true): void {
		const objects = this.#options.objects;
		for (const name of names) {
			const id = this.#forms.get(name);
			if (objects && id) releaseForm(objects, name, id, hide);
		}
	}

	/** Asks the running macro to stop; its Worker is stopped if it has not within `graceMillis`. */
	cancel(): void {
		if (!this.#channel || !this.#running || this.#runEnded.signal.aborted) return;
		this.#paused = undefined;
		this.#endInspection();
		this.#runEnded.abort();
		this.#channel.postMessage({ type: 'cancel' });
		this.#deadline.reset();
		this.#deadline.start(
			this.limits.graceMillis,
			'The macro did not stop when asked, so it was stopped.',
		);
		this.#finishModal({ status: 'cancel', ok: false });
	}

	/** Stops the Worker and refuses further runs. */
	dispose(): void {
		if (this.#disposed) return;
		this.#disposed = true;
		this.#stop('The macro session was closed.');
		this.#options.objects?.clear();
	}

	#serial<T>(work: () => Promise<T>): Promise<T> {
		if (this.#disposed) return Promise.reject(new Error('The macro session was closed.'));
		const next = this.#queue.then(() => {
			if (this.#disposed) throw new StoppedError('The macro session was closed.');
			return work();
		});
		this.#queue = next.catch(() => undefined);
		return next;
	}

	/** Loads the program when the Worker does not hold it, then sends `message` under the limits. */
	async #loadedThen(
		message: VbaPageMessage & { id: number },
	): Promise<Extract<Answer, { type: 'result' }>> {
		try {
			await this.#ensureLoaded();
		} catch (error) {
			if (!(error instanceof StoppedError)) throw error;
			return {
				type: 'result',
				id: message.id,
				result: { status: 'stopped', ok: false, message: error.message },
			};
		}
		if (message.type === 'run' && message.debug && !this.#loaded?.debugger)
			throw new VbaProtocolError('The macro Worker or application does not support debugging.');
		const answer = await this.#timed(message);
		if (answer.type !== 'result')
			throw new VbaProtocolError('The macro Worker answered with no result.');
		return answer;
	}

	async #ensureLoaded(): Promise<VbaLoadResult> {
		if (this.#loaded && this.#channel) return this.#loaded;
		if (!this.#program) throw new Error('Load a program before running it.');
		if (!this.#channel) await this.#startWorker();
		const answer = await this.#timed({ type: 'load', id: this.#next++, ...this.#program });
		if (answer.type !== 'loaded')
			throw new StoppedError(answer.result.message ?? 'The program did not load.');
		this.#loaded = {
			...(answer.debugger && this.#options.onPause ? { debugger: true as const } : {}),
			...(answer.evaluate && answer.debugger && this.#options.onPause
				? { evaluate: true as const }
				: {}),
			...(answer.inspect && answer.debugger && this.#options.onPause
				? { inspect: true as const }
				: {}),
			...(answer.modal ? { modal: true as const } : {}),
			...(answer.lazyUserForms && this.#forms.size ? { lazyUserForms: true as const } : {}),
			diagnostics: answer.diagnostics,
			procedures: answer.procedures,
		};
		this.#options.objects?.watch(this.#program.documentObjects, answer.procedures);
		return this.#loaded;
	}

	async #startWorker(): Promise<void> {
		const channel = await this.#options.start();
		if (this.#disposed) {
			channel.terminate();
			throw new StoppedError('The macro session was closed.');
		}
		this.#channel = channel;
		const ready = new Promise<void>((resolve, reject) => {
			this.#ready = { resolve, reject };
		});
		this.#unsubscribe = channel.onMessage((data) => this.#receive(channel, data));
		this.#deadline.start(
			this.limits.maxMillis + this.limits.graceMillis,
			'The macro Worker did not start.',
		);
		try {
			await ready;
		} finally {
			this.#deadline.clear();
		}
	}

	/**
	 * Sends a request under the time limit (paused while a dialog waits for the user). A Worker
	 * stopped meanwhile answers as a `stopped` result.
	 */
	async #timed(message: VbaPageMessage & { id: number }): Promise<Answer> {
		const channel = this.#channel;
		if (!channel) throw new StoppedError('The macro Worker is not running.');
		this.#runEnded = new AbortController();
		this.#debugRun = message.type === 'run' && message.debug ? message.id : undefined;
		this.#running =
			message.type === 'run' || message.type === 'event' || message.type === 'immediate';
		this.#deadline.start(this.limits.maxMillis + this.limits.graceMillis, TIME_LIMIT);
		this.#wallDeadline.start(this.limits.maxWallMillis + this.limits.graceMillis, TIME_LIMIT);
		try {
			return await new Promise<Answer>((resolve, reject) => {
				this.#pending.set(message.id, { resolve, reject });
				channel.postMessage(message);
			});
		} catch (error) {
			if (!(error instanceof StoppedError)) throw error;
			return {
				type: 'result',
				id: message.id,
				result: { status: 'stopped', ok: false, message: error.message },
			};
		} finally {
			this.#running = false;
			this.#debugRun = undefined;
			this.#answering = false;
			this.#pending.delete(message.id);
			this.#deadline.reset();
			this.#wallDeadline.reset();
			this.#runEnded.abort();
		}
	}

	#receive(channel: VbaWorkerChannel, data: unknown): void {
		if (channel !== this.#channel) return;
		let message: VbaWorkerMessage;
		try {
			message = parseWorkerMessage(data);
		} catch (error) {
			this.#stop(`The macro Worker sent a malformed message: ${(error as Error).message}`);
			return;
		}
		switch (message.type) {
			case 'ready':
				if (message.protocol !== VBA_RUN_PROTOCOL)
					this.#stop('The macro Worker speaks another protocol version.');
				this.#ready?.resolve();
				this.#ready = undefined;
				return;
			case 'loaded':
			case 'result': {
				const pending = this.#pending.get(message.id);
				if (pending) {
					this.#running = false;
					if (message.type === 'result') {
						this.#finishModal(message.result);
						// After End nothing holds a modeless form open. Otherwise a visible one stays.
						this.#releaseForms(message.released ?? [], message.result.status === 'end');
					}
					pending.resolve(message);
				}
				return;
			}
			case 'form-failed':
				if (this.#running) this.#releaseForms([message.module]);
				return;
			case 'debug':
				if (this.#running && !this.#runEnded.signal.aborted) this.#options.debug?.(message.text);
				return;
			case 'evaluated':
				if (this.#inspection?.kind === 'evaluated' && message.id === this.#inspection.id) {
					const resolve = this.#inspection.resolve;
					this.#evaluationDeadline.clear();
					this.#inspection = undefined;
					resolve(message.results);
				}
				return;
			case 'inspected':
				if (this.#inspection?.kind === 'inspected' && message.id === this.#inspection.id) {
					const resolve = this.#inspection.resolve;
					this.#evaluationDeadline.clear();
					this.#inspection = undefined;
					resolve(message.variables);
				}
				return;
			case 'assigned':
				if (this.#inspection?.kind === 'assigned' && message.id === this.#inspection.id) {
					const resolve = this.#inspection.resolve;
					this.#evaluationDeadline.clear();
					this.#inspection = undefined;
					resolve(message.result);
				}
				return;
			case 'host': {
				if (!this.#acceptCall()) return;
				const { type: _type, call, ...request } = message;
				void this.#answer(channel, call, () => {
					const objects = this.#options.objects;
					if (!objects) throw new VbaHostError(424, 'Object required');
					return objects.dispatch(request, this.#runEnded.signal);
				});
				return;
			}
			case 'ui':
				if (this.#acceptCall()) void this.#answerUi(channel, message.call, message);
				return;
			case 'fault':
				this.#stop(`The macro Worker failed: ${message.message}`);
		}
	}

	#acceptCall(): boolean {
		if (!this.#running || this.#runEnded.signal.aborted) return false;
		if (this.#answering) {
			this.#stop('The macro Worker sent another request before its previous request completed.');
			return false;
		}
		if (this.#options.allowed?.() === false) {
			this.#stop(NOT_ALLOWED);
			return false;
		}
		this.#answering = true;
		return true;
	}

	async #answerUi(channel: VbaWorkerChannel, call: number, request: VbaUiRequest): Promise<void> {
		const signal = this.#runEnded.signal;
		if (request.kind === 'debugger' && this.#debugRun === undefined) {
			this.#stop('The macro Worker requested debugging outside a debug run.');
			return;
		}
		// Unload is a program operation, not a wait for user input.
		if (request.kind === 'form-unload') {
			return this.#answer(channel, call, async () => {
				const objects = this.#options.objects;
				if (
					!objects ||
					!this.#loaded?.lazyUserForms ||
					this.#forms.get(request.module) !== request.object
				)
					throw new VbaHostError(445);
				return { t: 'boolean', v: unloadForm(objects, this, request.module, request.object) };
			});
		}
		const resume = this.#deadline.pause();
		try {
			await this.#answer(channel, call, async (): Promise<VbaWireValue> => {
				if (request.kind === 'debugger') {
					const paused = (this.#paused = {});
					let command: unknown;
					try {
						command = await this.#options.onPause?.(request.pause, signal);
					} finally {
						if (this.#paused === paused) {
							this.#paused = undefined;
							this.#endInspection();
						}
					}
					if (!isCommand(command)) throw new VbaProtocolError('Expected a debugger command.');
					return { t: 'string', v: command };
				}
				if (request.kind === 'form') {
					const form = this.#modal;
					if (!form || form.module !== request.module) throw new VbaHostError(445);
					const answer = await form.next();
					if (answer.t === 'empty' && form === this.#modal)
						this.#finishModal({ status: 'completed', ok: true });
					return answer;
				}
				const ui = this.#options.ui;
				if (!ui) throw new VbaHostError(445, 'MsgBox and InputBox are not available here.');
				if (request.kind === 'msgbox') {
					const button = Number(
						await ui.msgBox(request.prompt, request.buttons, request.title, signal),
					);
					return {
						t: 'integer',
						v: Number.isInteger(button) && button >= 0 && button <= 32767 ? button : 0,
					};
				}
				const text = await ui.inputBox(request.prompt, request.title, request.default, signal);
				return text === null ? { t: 'null' } : { t: 'string', v: String(text) };
			});
		} finally {
			resume();
		}
	}

	async #answer(
		channel: VbaWorkerChannel,
		call: number,
		work: () => Promise<VbaWireValue | undefined>,
	): Promise<void> {
		const signal = this.#runEnded.signal;
		let reply: VbaPageMessage;
		const waiting = this.#settled();
		if (waiting) {
			await waiting;
			if (signal.aborted) return;
			if (this.#options.allowed?.() === false) return this.#stop(NOT_ALLOWED);
		}
		const objects = this.#options.objects;
		objects?.takeEvents();
		try {
			const value = await work();
			if (signal.aborted) return;
			const events = objects?.takeEvents(true);
			reply = {
				type: 'reply',
				call,
				ok: true,
				...(value === undefined ? {} : { value }),
				...(events?.length ? { events } : {}),
			};
		} catch (error) {
			if (signal.aborted) return;
			objects?.takeEvents();
			reply =
				error instanceof VbaHostError
					? {
							type: 'reply',
							call,
							ok: false,
							error: { number: error.number, description: error.description },
						}
					: error instanceof VbaProtocolError
						? { type: 'reply', call, ok: false, error: { number: 440, description: error.message } }
						: {
								type: 'reply',
								call,
								ok: false,
								error: { number: 440, description: 'Automation error' },
							};
		}
		const settled = this.#settled();
		if (settled) await settled;
		if (channel === this.#channel && !signal.aborted) {
			this.#answering = false;
			try {
				channel.postMessage(reply);
			} catch {
				this.#stop('The macro Worker could not receive the application response.');
			}
		}
	}

	/** Until the handlers of another project have ended, outside the time limit; see `settle`. */
	#settled(): Promise<void> | undefined {
		const settled = this.#options.settle?.();
		if (!settled) return undefined;
		const resume = this.#deadline.pause();
		return settled.catch(() => undefined).then(resume);
	}

	/** Stops the Worker; what waits on it ends as `stopped`, and the next run starts another. */
	#stop(reason: string): void {
		this.#debugRun = undefined;
		this.#paused = undefined;
		this.#endInspection();
		this.#deadline.reset();
		this.#wallDeadline.reset();
		this.#running = false;
		this.#answering = false;
		this.#unsubscribe?.();
		this.#unsubscribe = undefined;
		this.#channel?.terminate();
		this.#channel = undefined;
		this.#loaded = undefined;
		this.#runEnded.abort();
		this.#finishModal({ status: 'stopped', ok: false, message: reason });
		const error = new StoppedError(reason);
		this.#ready?.reject(error);
		this.#ready = undefined;
		for (const pending of this.#pending.values()) pending.reject(error);
		this.#pending.clear();
		this.#releaseForms();
		// Objects made during runs lived in module variables the stopped Worker held.
		this.#options.objects?.release();
	}
}
