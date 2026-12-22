/**
 * Tells when a form's `UserForm_Initialize` starts and whether it finishes. The interpreter runs
 * it on the first use of a form and, when it fails, again on the next use; a caller's
 * `On Error Resume Next` hides that failure from the host. So the Worker's copy of the source gets
 * a call at the start of the procedure and before each of its normal exits. No line moves, and
 * positions on a changed line are mapped back.
 */
import { parseModule } from 'vba-interpreter/lang';
import { noMember, EMPTY, type VbaObject } from 'vba-interpreter/runtime';
import { forEachStatement } from 'vba-interpreter/semantic';
import type { VbaRunModule } from '../run/protocol';

interface Position {
	readonly module: string;
	readonly line: number;
	readonly column: number;
}

/** Where the Worker's copy differs: `length` characters were inserted at `column`. */
interface Insertion extends Position {
	readonly length: number;
}

export class FormInitialize {
	readonly #insertions = new Map<string, Insertion[]>();
	readonly modules: readonly VbaRunModule[];
	/** The one global the added calls use. No module of the project contains its name. */
	readonly globals: Readonly<Record<string, VbaObject>>;

	constructor(
		modules: readonly VbaRunModule[],
		forms: ReadonlyMap<string, string>,
		notify: (module: string, finished: boolean) => void,
	) {
		let name = 'FormInitialize_';
		const taken = (word: string) => modules.some((m) => m.source.toLowerCase().includes(word));
		while (forms.size && taken(name.toLowerCase())) name += '1';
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
		return this.#on(at).some((i) => i.column === at.column);
	}

	/** The position in the module as the page sent it. */
	original<T extends Position>(at: T): T {
		const before = this.#on(at).filter((i) => i.column < at.column);
		if (!before.length) return at;
		return { ...at, column: at.column - before.reduce((sum, i) => sum + i.length, 0) };
	}

	#on({ module, line }: Position): readonly Insertion[] {
		return this.#insertions.get(module.toLowerCase() + ':' + line) ?? [];
	}

	#mark({ name: module, source }: VbaRunModule, name: string, index: number): string | undefined {
		const parsed = parseModule(source, { moduleKind: 'document' });
		const inserts: { at: number; line: number; column: number; text: string }[] = [];
		for (const proc of parsed.module.members) {
			if (
				proc.kind !== 'ProcedureDeclaration' ||
				proc.procedureKind !== 'Sub' ||
				proc.name.name.toLowerCase() !== 'userform_initialize'
			)
				continue;
			const { offset, line, column } = proc.name.span.end;
			// `()` and what may follow it on the line. Any other header keeps the plain behaviour.
			const header = /^([ \t]*(?:\([ \t]*\))?)[ \t]*(?:['\r\n:]|$)/.exec(source.slice(offset));
			if (!header) return undefined;
			const skip = header[1]!.length;
			// The call starts after the `: ` that separates it from the header.
			inserts.push({ at: offset + skip, line, column: column + skip, text: `: ${name}.s${index}` });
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
				module,
				line,
				column: column + shift + (text.startsWith(': ') ? 2 : 0),
				length: text.length,
			});
			this.#insertions.set(key, known);
		}
		return result + source.slice(from);
	}
}
