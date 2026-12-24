/**
 * Tells when a form's `UserForm_Initialize` starts and whether it finishes. The interpreter runs
 * it on the first use of a form and, when it fails, again on the next use; a caller's
 * `On Error Resume Next` hides that failure from the host. So the Worker's copy of the source gets
 * a call at the start of the procedure and before each of its normal exits. No line moves, and
 * positions on a changed line are mapped back.
 *
 * The interpreter also takes a call of a form's Initialize from code for its first use, and skips
 * it on a loaded form, where VBA makes an ordinary call. So where the project has such a call, the
 * handler takes another name in the copy, the calls follow it, and a short procedure after the last
 * line of the module stands in as the event. Neither the name nor that procedure is ever reported.
 * The interpreter finds a form's procedures by the form's name alone, so a call in a `With` of a form
 * gets that name too. A form held in a variable is still not followed.
 *
 * VBA takes at most 1023 characters in a line. A form whose lines have no room for the calls runs
 * as it is, and a call that has no room for the new name keeps the old one.
 */
import { parseModule, tokenize } from 'vba-interpreter/lang';
import { noMember, EMPTY, type VbaObject } from 'vba-interpreter/runtime';
import { forEachStatement } from 'vba-interpreter/semantic';
import type { VbaLoadRequest, VbaRunModule } from '../run/protocol';

interface Position {
	readonly module: string;
	readonly line: number;
	readonly column: number;
}

/** Where a line of the Worker's copy differs: an added call at `column`, the `through` characters
 * added to the line up to there included. */
interface Insertion {
	readonly column: number;
	readonly through: number;
	/** Whether a call was added here, and not a name changed. */
	readonly call: boolean;
}

interface Edit {
	readonly at: number;
	/** Where the text it replaces ends. */
	readonly end: number;
	readonly line: number;
	readonly column: number;
	readonly text: string;
}

type Token = ReturnType<typeof tokenize>['tokens'][number];

const HANDLER = 'UserForm_Initialize';
/** The name in a token, without the brackets a foreign name may have. */
const plainName = (text: string) => text.replace(/^\[(.*)\]$/, '$1').toLowerCase();
const nameOf = (token: Token | undefined) => token && plainName(token.text);

interface HandlerCall {
	readonly token: Token;
	readonly form: string;
	/** In a `With`: the leading dot, and the subject to write before it. */
	readonly subject?: { readonly dot: Token; readonly text: string };
}

/** The subject of the `With` at `at` when it is one plain name, as a form's is. */
function withSubject(tokens: readonly Token[], at: number): string | undefined {
	const end = tokens[at + 2];
	const alone =
		!end || end.text === ':' || end.lineStart || /^(?:newline|comment|eof)$/.test(end.kind);
	return alone && tokens[at + 1]?.kind === 'word' ? tokens[at + 1]!.text : undefined;
}

/** The calls of a form's Initialize in one module, each with the form it belongs to. */
function handlerCalls(module: string, tokens: readonly Token[]): HandlerCall[] {
	const own = module.toLowerCase();
	const calls: HandlerCall[] = [];
	/** The subjects of the open `With` blocks, innermost last. */
	const subjects: (string | undefined)[] = [];
	tokens.forEach((token, at) => {
		const name = nameOf(token);
		const before = tokens[at - 1];
		if (name === 'with' && before?.text !== '.') {
			if (nameOf(before) === 'end') subjects.pop();
			else subjects.push(withSubject(tokens, at));
			return;
		}
		if (name !== HANDLER.toLowerCase() || token.kind !== 'word') return;
		if (/^(?:sub|function)$/i.test(before?.text ?? '')) return;
		if (before?.text !== '.') {
			calls.push({ token, form: own });
			return;
		}
		const formOf = (owner: string) => (owner === 'me' ? own : owner);
		// A leading dot belongs to a `With`, and a name after another dot is no form.
		if (before.lineStart || before.spaceBefore || tokens[at - 2]?.text === ':') {
			const text = subjects.at(-1);
			if (text)
				calls.push({ token, form: formOf(plainName(text)), subject: { dot: before, text } });
			return;
		}
		const owner = tokens[at - 3]?.text === '.' ? undefined : nameOf(tokens[at - 2]);
		if (owner) calls.push({ token, form: formOf(owner) });
	});
	return calls;
}

/** The most characters the interpreter, like VBA, takes in a line. */
const MAX_LINE = 1023;

/** What the lines of a source can still take. */
class LineRoom {
	readonly #left: number[];

	constructor(source: string) {
		this.#left = source.split(/\r\n|\r|\n/).map((line) => MAX_LINE - line.length);
	}

	/** Makes all the edits fit, or none of them. */
	take(edits: readonly Edit[]): boolean {
		const grow = (sign: number) => {
			for (const { line, text, at, end } of edits)
				this.#left[line - 1]! -= sign * (text.length - (end - at));
		};
		grow(1);
		if (edits.every(({ line }) => this.#left[line - 1]! >= 0)) return true;
		grow(-1);
		return false;
	}
}

/** A name no module contains. */
function unusedName(modules: readonly VbaRunModule[]): string {
	const used = new Set<string>();
	for (const { name, source } of modules)
		for (const text of [name, source])
			for (const [, suffix] of text.matchAll(/FormInitialize_(\d*)/gi)) used.add(suffix!);
	let free = 1;
	while (used.has(String(free))) free++;
	return 'FormInitialize_' + free;
}

export class FormInitialize {
	readonly #insertions = new Map<string, Insertion[]>();
	/** What the renamed handlers are called in the copy. */
	readonly #body: string;
	/** Per module with a renamed handler, its last line as sent and where the handler is declared. */
	readonly #renamed = new Map<string, { lines: number; line: number; column: number }>();
	readonly modules: readonly VbaRunModule[];
	/** The one global the added calls use. No module of the project contains its name. */
	readonly globals: Readonly<Record<string, VbaObject>>;

	constructor(
		modules: readonly VbaRunModule[],
		forms: ReadonlyMap<string, string>,
		/** The conditional compilation constants, which decide what the interpreter compiles. */
		readonly constants: VbaLoadRequest['constants'],
		notify: (module: string, finished: boolean) => void,
	) {
		const name = forms.size ? unusedName(modules) : '';
		const marked: string[] = [];
		this.#body = name + 'Body';
		const calls = new Map<string, HandlerCall[]>();
		const called = new Set<string>();
		// A module without the name needs no scan.
		for (const m of forms.size ? modules : []) {
			if (!m.source.toLowerCase().includes(HANDLER.toLowerCase())) continue;
			const found = handlerCalls(m.name, tokenize(m.source).tokens);
			calls.set(m.name, found);
			for (const { form } of found) called.add(form);
		}
		const edits = new Map<string, { edits: Edit[]; event: string }>();
		/** Forms whose renamed handler other modules may call. */
		const open = new Set<string>();
		for (const m of modules) {
			if (!forms.has(m.name)) continue;
			const key = m.name.toLowerCase();
			const found = this.#mark(m, name, marked.length, called.has(key));
			if (!found) continue;
			if (found.open) open.add(key);
			edits.set(m.name, found);
			marked.push(m.name);
		}
		this.modules = modules.map((m) => {
			const own = edits.get(m.name);
			const key = m.name.toLowerCase();
			const changes = [...(own?.edits ?? [])];
			const renamed = (calls.get(m.name) ?? []).filter(
				({ form }) => this.#renamed.has(form) && (form === key || open.has(form)),
			);
			const room = renamed.length ? new LineRoom(m.source) : undefined;
			room?.take(changes);
			for (const { token, subject } of renamed) {
				const call: Edit[] = [];
				const change = ({ span }: Token, text: string) =>
					call.push({ ...span.start, at: span.start.offset, end: span.end.offset, text });
				// The dot is replaced, not added to: the statement still starts where it did.
				if (subject) change(subject.dot, subject.text + '.');
				change(token, this.#body);
				if (room!.take(call)) changes.push(...call);
			}
			if (!changes.length) return m;
			return { ...m, source: this.#edit(m, changes) + (own?.event ?? '') };
		});
		const call = (member: string) => {
			const [, finished, index] = /^([sf])(\d+)$/i.exec(member) ?? [];
			const module = marked[Number(index)];
			if (!module) return noMember(member);
			notify(module, finished!.toLowerCase() === 'f');
			return EMPTY;
		};
		this.globals = marked.length
			? {
					[name]: {
						typeName: () => name,
						get: (member) => call(member),
						let: (member) => noMember(member),
						set: (member) => noMember(member),
						call,
					},
				}
			: {};
	}

	/** Whether this is an added call, which a debugger passes over. */
	isAdded(at: Position): boolean {
		if (this.#standsIn(at)) return true;
		const last = this.#before(at, at.column + 1);
		return !!last?.call && last.column === at.column;
	}

	/** Whether a position is in the procedure that stands in for a renamed handler. */
	#standsIn({ module, line }: Position): boolean {
		return line > (this.#renamed.get(module.toLowerCase())?.lines ?? Infinity);
	}

	/** A paused stack as the page knows it: without the stand-in, and with the handler's own name. */
	stack<T extends Position & { readonly procedure: string }>(frames: readonly T[]): T[] {
		return frames
			.filter((frame) => !this.#standsIn(frame))
			.map((frame) => ({ ...this.original(frame), procedure: this.text(frame.procedure) }));
	}

	/** Text of the interpreter, such as an error, with the handler's own name. */
	text(value: string): string {
		return this.#renamed.size ? value.replaceAll(this.#body, HANDLER) : value;
	}

	/** The procedures as the page sent them. */
	procedures<T extends { readonly module: string; readonly name: string }>(
		list: readonly T[],
	): T[] {
		return list.flatMap((p) => {
			if (!this.#renamed.has(p.module.toLowerCase())) return [p];
			if (p.name.toLowerCase() === HANDLER.toLowerCase()) return [];
			return p.name === this.#body ? [{ ...p, name: HANDLER }] : [p];
		});
	}

	/** The position in the module as the page sent it. */
	original<T extends Position>(at: T): T {
		const renamed = this.#standsIn(at) && this.#renamed.get(at.module.toLowerCase());
		if (renamed) return { ...at, line: renamed.line, column: renamed.column };
		const last = this.#before(at, at.column);
		return last ? { ...at, column: at.column - last.through } : at;
	}

	/** The last insertion on the line before `column`. A line can hold very many. */
	#before({ module, line }: Position, column: number): Insertion | undefined {
		const found = this.#insertions.get(module.toLowerCase() + ':' + line) ?? [];
		let low = 0;
		let high = found.length;
		while (low < high) {
			const middle = (low + high) >> 1;
			if (found[middle]!.column < column) low = middle + 1;
			else high = middle;
		}
		return found[low - 1];
	}

	/** The changes to a form's module; undefined when it has no Initialize the interpreter runs. */
	#mark(
		{ name: module, source }: VbaRunModule,
		name: string,
		index: number,
		called: boolean,
	): { edits: Edit[]; event: string; open: boolean } | undefined {
		const parsed = parseModule(source, { moduleKind: 'document', constants: this.constants });
		const { tokens } = tokenize(source);
		const next = new Map(tokens.map((token, at) => [token.span.start.offset, at + 1]));
		const inserts: Edit[] = [];
		const handlers = parsed.module.members.filter(
			(member) =>
				member.kind === 'ProcedureDeclaration' &&
				member.procedureKind === 'Sub' &&
				member.name.name.toLowerCase() === HANDLER.toLowerCase(),
		);
		for (const proc of handlers) {
			if (proc.kind !== 'ProcedureDeclaration') continue;
			// The header ends with the name or its empty parentheses, perhaps on a later line. The
			// interpreter does not run a handler with parameters as the event.
			const after = next.get(proc.name.span.start.offset);
			if (after === undefined) return undefined;
			const opens = tokens[after]?.text === '(';
			if (opens && tokens[after + 1]?.text !== ')') return undefined;
			if (called && handlers.length === 1 && proc.endSpan) {
				const { start, end } = proc.name.span;
				const { line, column } = start;
				const lines = source.split(/\r\n|\r|\n/).length;
				const edit = { at: start.offset, end: end.offset, line, column, text: this.#body };
				if (!new LineRoom(source).take([edit])) return undefined;
				this.#renamed.set(module.toLowerCase(), { lines, line, column });
				const scope = proc.scope ?? 'Public';
				return {
					edits: [edit],
					// The empty line ends a continuation the module may stop in.
					event: `\n\n${scope} Sub ${HANDLER}(): ${name}.s${index}: ${this.#body}: ${name}.f${index}: End Sub`,
					open: scope !== 'Private',
				};
			}
			const { offset, line, column } = (opens ? tokens[after + 1]! : proc.name).span.end;
			// The call starts after the `: ` that separates it from the header.
			inserts.push({ at: offset, end: offset, line, column, text: `: ${name}.s${index}` });
			const finish = ({ start }: typeof proc.span) =>
				inserts.push({
					at: start.offset,
					end: start.offset,
					line: start.line,
					column: start.column,
					text: `${name}.f${index}: `,
				});
			forEachStatement(proc.body, (s) => {
				if (s.kind === 'Exit' && s.target === 'Sub') finish(s.span);
			});
			if (!proc.endSpan) return undefined;
			finish(proc.endSpan);
		}
		if (!inserts.length || !new LineRoom(source).take(inserts)) return undefined;
		return { edits: inserts, event: '', open: false };
	}

	/** The source of `module` with `edits`, and how to map positions in it back. */
	#edit({ name: module, source }: VbaRunModule, edits: Edit[]): string {
		let result = '';
		let from = 0;
		const shifted = new Map<number, number>();
		for (const { at, end, line, column, text } of edits.sort((a, b) => a.at - b.at)) {
			result += source.slice(from, at) + text;
			from = end;
			const shift = shifted.get(line) ?? 0;
			const through = shift + text.length - (end - at);
			shifted.set(line, through);
			const key = module.toLowerCase() + ':' + line;
			const known = this.#insertions.get(key) ?? [];
			known.push({
				column: column + shift + (text.startsWith(': ') ? 2 : 0),
				through,
				call: at === end,
			});
			this.#insertions.set(key, known);
		}
		return result + source.slice(from);
	}
}
