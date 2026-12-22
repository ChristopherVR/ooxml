/**
 * Tells when a form's `UserForm_Initialize` starts and whether it finishes. The interpreter runs
 * it on the first use of a form and, when it fails, again on the next use; a caller's
 * `On Error Resume Next` hides that failure from the host. So the Worker's copy of the source gets
 * a call at the start of the procedure and before each of its normal exits. No line moves, and
 * positions on a changed line are mapped back.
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
}

/** A name no module contains. */
function unusedName(modules: readonly VbaRunModule[]): string {
	const used = new Set<string>();
	for (const { name, source } of modules)
		for (const text of [name, source])
			for (const [, suffix] of text.matchAll(/FormInitialize_(\w*)/gi)) used.add(suffix!);
	let free = 1;
	while (used.has(String(free))) free++;
	return 'FormInitialize_' + free;
}

export class FormInitialize {
	readonly #insertions = new Map<string, Insertion[]>();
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
		this.modules = modules.map((m) => {
			if (!forms.has(m.name)) return m;
			const source = this.#mark(m, name, marked.length);
			if (source === undefined) return m;
			marked.push(m.name);
			return { ...m, source };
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
		return this.#before(at, at.column + 1)?.column === at.column;
	}

	/** The position in the module as the page sent it. */
	original<T extends Position>(at: T): T {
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

	#mark({ name: module, source }: VbaRunModule, name: string, index: number): string | undefined {
		const parsed = parseModule(source, { moduleKind: 'document', constants: this.constants });
		const { tokens } = tokenize(source);
		const next = new Map(tokens.map((token, at) => [token.span.start.offset, at + 1]));
		const inserts: { at: number; line: number; column: number; text: string }[] = [];
		for (const proc of parsed.module.members) {
			if (
				proc.kind !== 'ProcedureDeclaration' ||
				proc.procedureKind !== 'Sub' ||
				proc.name.name.toLowerCase() !== 'userform_initialize'
			)
				continue;
			// The header ends with the name or its empty parentheses, perhaps on a later line. The
			// interpreter does not run a handler with parameters as the event.
			const after = next.get(proc.name.span.start.offset);
			if (after === undefined) return undefined;
			const opens = tokens[after]?.text === '(';
			if (opens && tokens[after + 1]?.text !== ')') return undefined;
			const { offset, line, column } = (opens ? tokens[after + 1]! : proc.name).span.end;
			// The call starts after the `: ` that separates it from the header.
			inserts.push({ at: offset, line, column, text: `: ${name}.s${index}` });
			const finish = ({ start }: typeof proc.span) =>
				inserts.push({
					at: start.offset,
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
		if (!inserts.length) return undefined;
		let result = '';
		let from = 0;
		const shifted = new Map<number, number>();
		for (const { at, line, column, text } of inserts.sort((a, b) => a.at - b.at)) {
			result += source.slice(from, at) + text;
			from = at;
			const shift = shifted.get(line) ?? 0;
			shifted.set(line, shift + text.length);
			const key = module.toLowerCase() + ':' + line;
			const known = this.#insertions.get(key) ?? [];
			known.push({
				column: column + shift + (text.startsWith(': ') ? 2 : 0),
				through: shift + text.length,
			});
			this.#insertions.set(key, known);
		}
		return result + source.slice(from);
	}
}
