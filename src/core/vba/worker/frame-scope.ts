/**
 * What the names in a watch, a breakpoint condition or a paused Immediate line mean. The
 * interpreter has no hook to evaluate code in a paused frame, so only copies can be offered: the
 * frame's scalar locals and the project's constants. A name that means anything else in that
 * frame (an object, a module variable, a procedure) is refused, never resolved to a built-in
 * function that happens to share it.
 */
import {
	forEachChild,
	type AsClause,
	type Expression,
	type NameExpression,
	type NameRef,
	type ProcedureDeclaration,
} from 'vba-interpreter/lang';
import { forEachStatement } from 'vba-interpreter/semantic';
import type { VbaDebugFrame, VbaDebugLocal } from '../run/debug';
import type { VbaLoadRequest } from '../run/protocol';
import {
	declare,
	lines,
	namesIn,
	read,
	type Constant,
	type Entry,
	type Module,
	type Node,
	type Path,
} from './project-constants';

/** One procedure's view: what a generated function in its module may use. */
export interface FrameScope {
	/** Distinguishes procedures (a Property Get and Let share a name). */
	readonly key: string;
	/** The type a local is declared with; its value tells which, unless it is a Variant. */
	typeOf(local: VbaDebugLocal): string;
	/** The variables and constants `names` need, or the name that is not available. */
	resolve(
		names: readonly Path[],
		locals: ReadonlyMap<string, unknown>,
	):
		| { readonly unavailable: string }
		| {
				/** Lower-case names of the locals used. */
				readonly used: ReadonlySet<string>;
				readonly module: Module;
				/** The procedure's own `Const` lines. */
				readonly constants: string;
				readonly modules: readonly Module[];
		  };
}

/** The declared type of a scalar with this value type; the rest exist only in a Variant. */
const TYPES: Readonly<Record<number, string>> = {
	2: 'Integer',
	3: 'Long',
	4: 'Single',
	5: 'Double',
	6: 'Currency',
	7: 'Date',
	8: 'String',
	11: 'Boolean',
	17: 'Byte',
	20: 'LongLong',
};

/** State of the run itself, which the copy does not have. */
const RUN_STATE = new Set(['err', 'erl', 'rnd', 'me']);

export class ProjectScope {
	#entries: Entry[] | undefined;
	readonly #frames = new Map<ProcedureDeclaration, FrameScope>();

	constructor(
		readonly modules: readonly Module[],
		/** The `#Const` values the project is compiled with. */
		readonly conditions: VbaLoadRequest['constants'],
	) {}

	frame(frame: VbaDebugFrame): FrameScope | undefined {
		// Read once, and only for a run that evaluates something.
		const entries = (this.#entries ??= this.modules.map((module) => read(module, this.conditions)));
		const own = entries.find((e) => e.module.name.toLowerCase() === frame.module.toLowerCase());
		const procedure = own?.node.members.find(
			(m): m is ProcedureDeclaration =>
				m.kind === 'ProcedureDeclaration' &&
				m.span.start.line <= frame.line &&
				m.span.end.line >= frame.line,
		);
		if (!own || !procedure) return;
		let scope = this.#frames.get(procedure);
		if (!scope) this.#frames.set(procedure, (scope = scopeOf(entries, own, procedure)));
		return scope;
	}
}

function scopeOf(
	entries: readonly Entry[],
	own: Entry,
	procedure: ProcedureDeclaration,
): FrameScope {
	/** Declared names, and whether each is a Variant. */
	const declared = new Map<string, boolean>();
	const variant = ({ name, suffix }: NameRef, as: AsClause | null = null) =>
		as ? as.type.builtin === 'Variant' : !suffix && !own.typed.has(name.charAt(0).toLowerCase());
	const add = (name: NameRef, as: AsClause | null) =>
		declared.set(name.name.toLowerCase(), variant(name, as));
	if (procedure.procedureKind !== 'Sub') add(procedure.name, procedure.returnType);
	for (const item of procedure.parameters) add(item.name, item.asClause);
	const named = new Map<string, Constant>();
	forEachStatement(procedure.body, (statement) => {
		if (statement.kind === 'VariableDeclaration')
			for (const item of statement.declarators) add(item.name, item.asClause);
		if (statement.kind === 'ConstDeclaration') declare(named, own.module.source, statement);
	});
	// An undeclared variable has the type its first use gives it.
	const implicit = new Map<string, NameRef>();
	const pending: Node[] = [...procedure.body];
	while (pending.length) {
		const node = pending.pop()! as Node | Expression;
		if (node.kind === 'Name') {
			const { name } = node as NameExpression;
			const key = name.name.toLowerCase();
			const first = implicit.get(key);
			if (!first || name.span.start.offset < first.span.start.offset) implicit.set(key, name);
		} else forEachChild(node, (child) => pending.push(child));
	}
	return {
		key: `${own.module.name}:${procedure.span.start.offset}`,
		typeOf({ name, vt }) {
			const key = name.toLowerCase();
			const first = implicit.get(key);
			const any = declared.get(key) ?? (!first || variant(first));
			return (!any && TYPES[vt]) || 'Variant';
		},
		resolve(names, locals) {
			const used = new Set<string>();
			const mine = new Set<Constant>();
			const needed = new Map<Entry, Set<Constant>>([[own, new Set()]]);
			// What a constant needs is added while the list is walked.
			const pending = names.map((path) => ({ path, from: own, inside: true }));
			const take = (set: Set<Constant>, constant: Constant, from: Entry, inside = false) => {
				if (set.has(constant)) return;
				set.add(constant);
				for (const path of namesIn([constant.node])) pending.push({ path, from, inside });
			};
			for (const { path, from, inside } of pending) {
				const [name, member] = path;
				const key = name.toLowerCase();
				if (inside) {
					const constant = named.get(key);
					if (locals.has(key)) used.add(key);
					else if (constant) take(mine, constant, own, true);
					else if (RUN_STATE.has(key) || declared.has(key)) return { unavailable: name };
					if (locals.has(key) || constant) continue;
				}
				const shared = (entry: Entry, constant: Constant) => {
					const set = needed.get(entry) ?? new Set();
					needed.set(entry, set);
					take(set, constant, entry);
				};
				const constant = from.constants.get(key);
				if (constant) {
					shared(from, constant);
					continue;
				}
				if (from.others.has(key)) return { unavailable: name };
				const owner = entries.find((e) => e.constants.get(key)?.global);
				if (owner) {
					shared(owner, owner.constants.get(key)!);
					continue;
				}
				const module = entries.find((e) => e.module.name.toLowerCase() === key);
				const qualified = member && module?.constants.get(member.toLowerCase());
				if (module && qualified && (qualified.global || module === from)) shared(module, qualified);
				else if (module) return { unavailable: member ? `${name}.${member}` : name };
				else if (entries.some((e) => e.others.get(key))) return { unavailable: name };
			}
			const [module, ...modules] = Array.from(needed, ([entry, constants]) => ({
				...entry.module,
				source: [...entry.options, ...lines(constants)].join('\r\n'),
			}));
			return {
				used,
				module: { ...module!, kind: 'standard' },
				constants: lines(mine).join('\r\n'),
				modules,
			};
		},
	};
}
