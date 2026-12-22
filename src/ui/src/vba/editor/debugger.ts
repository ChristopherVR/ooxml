import type {
	VbaBreakpoint,
	VbaDebugCommand,
	VbaDebugFrame,
	VbaDebugPause,
	VbaDebugSettings,
	VbaEvaluation,
	VbaEvaluationError,
	VbaSourceLine,
} from 'ooxml-core/vba/run';
import type { VbaTranslate } from '../strings/index';

/** The visible editor uses code lines. The worker sees hidden module headers too. */
type Headers = ReadonlyMap<string, number>;
type Update = (frame?: VbaDebugFrame) => void;
/** Reads a frame of the current pause; every answer is undefined once it is over. */
export interface FrameReader {
	evaluate(code: readonly string[], frame: number): Promise<readonly VbaEvaluation[] | undefined>;
	print(code: string, frame: number): Promise<VbaEvaluation | undefined>;
}

/** Most watches kept; one evaluation request holds as many. */
export const MAX_WATCHES = 64;
export const MAX_EXPRESSION = 1024;

/** VBA names ignore case; the text inside another expression may not. */
export const watchKey = (code: string) =>
	/^[\p{L}\p{Nd}_]+$/u.test(code) ? code.toLowerCase() : code;

/** A failed evaluation in the reader's language; VBA's own errors keep their number and text. */
export function evaluationMessage(error: VbaEvaluationError, t: VbaTranslate): string {
	const { reason, name = '', number = 0, description = '' } = error;
	if (reason === 'name') return t('evaluateName', { name });
	if (reason === 'statement') return t('evaluateStatement');
	if (reason === 'frame') return t('evaluateFrame');
	if (reason === 'limit') return t('evaluateLimit');
	if (reason === 'type') return t('evaluateType');
	if (reason === 'syntax') return `${t('evaluateSyntax')} ${description}`.trim();
	return t('evaluateError', { number, description });
}

/** One editor's breakpoints, watches and suspended command. No live object references:
 * expressions are evaluated in the Worker, over copies of the selected frame. Only one snapshot exists at a time, and only while paused. */
export class EditorDebugger {
	#points: VbaBreakpoint[] = [];
	lastPoint: (VbaBreakpoint & { added: boolean }) | undefined;
	#finish: ((command: VbaDebugCommand) => void) | undefined;
	#headers: Headers | undefined;
	#watched = new Map<string, string>();
	#results = new Map<string, VbaEvaluation>();
	#reader: FrameReader | undefined;
	#snapshot: VbaDebugPause | undefined;
	#frame = 0;
	constructor(private readonly update: Update) {}

	get running() {
		return !!this.#headers;
	}
	get snapshot() {
		return this.#snapshot;
	}
	get frame() {
		return this.#frame;
	}
	get current() {
		return this.#snapshot?.stack[this.#frame];
	}
	get breakpoints(): readonly VbaBreakpoint[] {
		return this.#points;
	}
	get watches(): ReadonlyMap<string, string> {
		return this.#watched;
	}

	get watchesFull() {
		return this.#watched.size >= MAX_WATCHES;
	}
	readonly maxExpression = MAX_EXPRESSION;
	readonly explain = evaluationMessage;

	isWatched(name: string) {
		return this.#watched.has(watchKey(name));
	}

	/** What a watch that is not itself a listed local came to; undefined until it is known. */
	result(key: string): VbaEvaluation | undefined {
		return this.#results.get(key);
	}

	toggle(module: string, line: number) {
		if (this.running || !module || line < 1 || !Number.isSafeInteger(line)) return;
		const points = this.#points;
		const index = points.findIndex((item) => item.module === module && item.line === line);
		if (index >= 0) this.#points = points.filter((_, i) => i !== index);
		else if (points.length < 1024 && module.length <= 128)
			this.#points = [...points, { module, line }];
		else return;
		this.lastPoint = { module, line, added: index < 0 };
		this.update();
	}

	/** Pauses at a breakpoint only when `text` is True; blank text pauses every time. */
	setCondition(module: string, line: number, text: string) {
		// Kept as typed: trimming here would take the space out of a field being edited.
		const condition = text.trim() && text;
		if (this.running || text.length > MAX_EXPRESSION) return;
		this.#points = this.#points.map((point) =>
			point.module === module && point.line === line
				? { module, line, ...(condition && { condition }) }
				: point,
		);
		this.update();
	}

	clearBreakpoints(module?: string) {
		if (this.running) return;
		this.lastPoint = undefined;
		this.#points = module ? this.#points.filter((p) => p.module !== module) : [];
		this.update();
	}

	watch(name: string) {
		const key = watchKey(name);
		if (
			!this.#watched.delete(key) &&
			this.#watched.size < MAX_WATCHES &&
			this.current?.locals.some((l) => l.name === name)
		)
			this.#watched.set(key, name);
		this.update();
	}

	/** Watches an expression, now or before a run. False when it is empty, too long or one too many. */
	addWatch(text: string): boolean {
		const code = text.trim();
		const key = watchKey(code);
		if (!code || code.length > MAX_EXPRESSION || /[\r\n]/.test(code)) return false;
		if (!this.#watched.has(key) && this.#watched.size >= MAX_WATCHES) return false;
		this.#watched.set(key, code);
		this.#refresh();
		this.update();
		return true;
	}

	removeWatch(key: string) {
		if (this.#watched.delete(key)) this.update();
	}

	/** Evaluates the watches that are not simply a listed local of the selected frame. */
	#refresh() {
		this.#results = new Map();
		const results = this.#results;
		const locals = new Set(this.current?.locals.map((l) => l.name.toLowerCase()));
		const codes = [...this.#watched].filter(([key]) => !locals.has(key));
		if (!this.#reader || !this.#snapshot || !codes.length) return;
		const asked = this.#reader.evaluate(
			codes.map(([, code]) => code),
			this.#frame,
		);
		void asked.then(
			(values) => {
				// Another pause, frame or watch has asked again since.
				if (!values || results !== this.#results) return;
				codes.forEach(([key], i) => values[i] && results.set(key, values[i]));
				this.update();
			},
			() => undefined,
		);
	}

	/** Prints Immediate code in the selected frame; resolves to what went wrong, if anything. */
	async print(code: string) {
		return (await this.#reader?.print(code, this.#frame))?.error;
	}

	select(index: number) {
		const frame = this.#snapshot?.stack[index];
		if (!frame) return;
		this.#frame = index;
		this.#refresh();
		this.update(frame);
	}

	start(headers: Headers, breakOnEntry: boolean): VbaDebugSettings {
		this.lastPoint = undefined;
		this.#headers = headers;
		this.update();
		return {
			breakOnEntry,
			breakpoints: this.#points.flatMap(({ module, line, condition }) => {
				const offset = headers.get(module.toLowerCase());
				return offset === undefined
					? []
					: [{ module, line: line + offset, ...(condition && { condition: condition.trim() }) }];
			}),
		};
	}

	hold(data: VbaDebugPause, signal: AbortSignal, reader?: FrameReader): Promise<VbaDebugCommand> {
		const headers = this.#headers;
		if (this.#finish || !headers || signal.aborted) return Promise.resolve('stop');
		const visible = <T extends VbaSourceLine>(item: T) => ({
			...item,
			line: Math.max(1, item.line - (headers.get(item.module.toLowerCase()) ?? 0)),
		});
		if (data.stack.some((frame) => !headers.has(frame.module.toLowerCase())))
			return Promise.resolve('stop');
		this.#snapshot = {
			...data,
			stack: data.stack.map(visible),
			...(data.deferredFrom ? { deferredFrom: visible(data.deferredFrom) } : {}),
		};
		this.#frame = 0;
		this.#reader = reader;
		this.#refresh();
		return new Promise((resolve) => {
			const cancel = () => this.resume('stop');
			signal.addEventListener('abort', cancel, { once: true });
			this.#finish = (command) => {
				signal.removeEventListener('abort', cancel);
				this.#finish = undefined;
				this.#snapshot = undefined;
				this.#reader = undefined;
				this.#results = new Map();
				resolve(command);
				this.update();
			};
			this.update(this.current);
		});
	}

	resume(command: VbaDebugCommand) {
		this.#finish?.(command);
	}

	end() {
		this.resume('stop');
		this.#headers = undefined;
		this.update();
	}

	reset() {
		this.lastPoint = undefined;
		this.#points = [];
		this.#watched.clear();
		this.end();
	}
}

export type DebugAction = VbaDebugCommand | 'pause' | 'toggle' | 'condition' | 'clear';

/** Return a VBA command only for an unambiguous chord, leaving Alt+F8 to the document. */
export function debugKey(event: KeyboardEvent): DebugAction | undefined {
	if (event.defaultPrevented || event.altKey || event.metaKey) return;
	const { key, ctrlKey, shiftKey } = event;
	if (key === 'F8') {
		if (!ctrlKey) return shiftKey ? 'stepOver' : 'stepInto';
		if (shiftKey) return 'stepOut';
	}
	if (key === 'F9' && ctrlKey === shiftKey) return ctrlKey ? 'clear' : 'toggle';
	if ((key === 'Pause' || key === 'Cancel') && ctrlKey && !shiftKey) return 'pause';
	return;
}
