/**
 * What the names in a watch, a breakpoint condition or a paused Immediate line mean. The
 * interpreter has no hook to evaluate code in a paused frame, so only copies can be offered: the
 * frame's scalar locals and the project's constants. A name that means anything else in that
 * frame (an object, a module variable, a procedure) is refused, never resolved to a built-in
 * function that happens to share it.
 */
import {
	forEachChild,
	parseModule,
	type ModuleNode,
	type ProcedureDeclaration,
} from 'vba-interpreter/lang';
import { forEachStatement } from 'vba-interpreter/semantic';
import type { VbaDebugFrame } from '../run/debug';
import type { VbaLoadRequest } from '../run/protocol';
import type { prepareBasic } from './basic';

type Module = ReturnType<typeof prepareBasic>[number];
type Node = Parameters<typeof forEachChild>[0];

interface Entry {
	readonly module: Module;
	readonly node: ModuleNode;
	/** Constants and enums by lower-case name; true when other modules see them. */
	readonly constants: ReadonlyMap<string, boolean>;
	/** Every other declaration, the same way. */
	readonly others: ReadonlyMap<string, boolean>;
	/** The options and constants as source, and the names that source uses. */
	readonly source: string;
	readonly uses: readonly string[];
}

/** One procedure's view: what a generated function in its module may use. */
export interface FrameScope {
	/** Distinguishes procedures (a Property Get and Let share a name). */
	readonly key: string;
	readonly module: Module;
	/** The procedure's own `Const` lines. */
	readonly constants: string;
	/** Other modules whose constants `names` need, or the name that is not available. */
	resolve(
		names: readonly string[],
		locals: ReadonlySet<string>,
	): { readonly unavailable: string } | { readonly modules: readonly Module[] };
}

/** State of the run itself, which the copy does not have. */
const RUN_STATE = new Set(['err', 'erl', 'rnd', 'me']);

/** Every plain name an expression or statement reads, as written. */
export function namesIn(roots: Iterable<Node>): string[] {
	const names: string[] = [];
	const pending = [...roots];
	while (pending.length) {
		const node = pending.pop()!;
		if (node.kind === 'Me') names.push('Me');
		if (node.kind === 'Name' && 'name' in node)
			names.push((node as Node & { name: { name: string } }).name.name);
		else forEachChild(node, (child) => pending.push(child));
	}
	return names;
}

const slice = (source: string, node: Node) =>
	source.slice(node.span.start.offset, node.span.end.offset);

function read(module: Module, conditions: VbaLoadRequest['constants']): Entry {
	const node = parseModule(module.source, {
		moduleKind: module.kind,
		basic: module.basic === true,
		constants: conditions,
	}).module;
	const constants = new Map<string, boolean>();
	const others = new Map<string, boolean>();
	const lines = ['Option Explicit'];
	const used: Node[] = [];
	const standard = module.kind === 'standard';
	for (const member of node.members) {
		switch (member.kind) {
			case 'OptionBase':
			case 'OptionCompare':
				lines.push(slice(module.source, member));
				break;
			case 'ConstDeclaration':
				for (const item of member.declarators)
					constants.set(
						item.name.name.toLowerCase(),
						standard && (member.scope === 'Public' || member.scope === 'Global'),
					);
				lines.push(slice(module.source, member));
				used.push(member);
				break;
			case 'EnumDeclaration':
				for (const item of [member, ...member.members])
					constants.set(item.name.name.toLowerCase(), member.scope !== 'Private');
				lines.push(slice(module.source, member));
				used.push(member);
				break;
			case 'VariableDeclaration':
				for (const item of member.declarators)
					others.set(
						item.name.name.toLowerCase(),
						standard && (member.keyword === 'Public' || member.keyword === 'Global'),
					);
				break;
			case 'ProcedureDeclaration':
			case 'DeclareStatement':
				others.set(member.name.name.toLowerCase(), standard && member.scope !== 'Private');
		}
	}
	return { module, node, constants, others, source: lines.join('\r\n'), uses: namesIn(used) };
}

export class ProjectScope {
	#entries: Entry[] | undefined;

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
		const declared = new Set(procedure.parameters.map((p) => p.name.name.toLowerCase()));
		const constants: Node[] = [];
		const named = new Set<string>();
		forEachStatement(procedure.body, (statement) => {
			if (statement.kind === 'VariableDeclaration')
				for (const item of statement.declarators) declared.add(item.name.name.toLowerCase());
			if (statement.kind !== 'ConstDeclaration') return;
			constants.push(statement);
			for (const item of statement.declarators) named.add(item.name.name.toLowerCase());
		});
		const uses = namesIn(constants);
		return {
			key: `${own.module.name}:${procedure.span.start.offset}`,
			module: { ...own.module, kind: 'standard', source: own.source },
			constants: constants.map((node) => slice(own.module.source, node)).join('\r\n'),
			resolve(names, locals) {
				const needed = new Set<Entry>();
				const check = (name: string): string | undefined => {
					const key = name.toLowerCase();
					if (locals.has(key) || named.has(key)) return;
					if (RUN_STATE.has(key) || declared.has(key)) return name;
					return shared(name, own);
				};
				const shared = (name: string, from: Entry): string | undefined => {
					const key = name.toLowerCase();
					if (from.constants.has(key)) return;
					if (from.others.has(key)) return name;
					const owner = entries.find((e) => e.constants.get(key));
					if (owner) needed.add(owner);
					else if (entries.some((e) => e.others.get(key) || e.module.name.toLowerCase() === key))
						return name;
					return;
				};
				for (const name of [...names, ...uses]) {
					const unavailable = check(name);
					if (unavailable) return { unavailable };
				}
				for (const name of own.uses) shared(name, own);
				// A Set visits what is added while it is walked.
				for (const entry of needed) for (const name of entry.uses) shared(name, entry);
				needed.delete(own);
				return {
					modules: Array.from(needed, (entry) => ({ ...entry.module, source: entry.source })),
				};
			},
		};
	}
}
