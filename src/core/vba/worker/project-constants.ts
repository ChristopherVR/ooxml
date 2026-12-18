/**
 * The constants and enums of a project, each with its own line of source, so that an expression is
 * compiled with those it needs and not with every one the project has.
 */
import {
	forEachChild,
	parseModule,
	type ConstDeclaration,
	type Expression,
	type ModuleNode,
	type TypeRef,
} from 'vba-interpreter/lang';
import type { VbaLoadRequest } from '../run/protocol';
import type { prepareBasic } from './basic';

export type Module = ReturnType<typeof prepareBasic>[number];
export type Node = Parameters<typeof forEachChild>[0];

/** A name as written with what follows its dots: `Module.Constant`. */
export type Path = readonly [string, ...string[]];

/** One constant or one enum, as a line of source of its own. */
export interface Constant {
	/** Whether other modules see it. */
	readonly global: boolean;
	readonly at: number;
	readonly source: string;
	readonly node: Node;
}
type Constants = ReadonlyMap<string, Constant>;

export interface Entry {
	readonly module: Module;
	readonly node: ModuleNode;
	/** Constants and enums by lower-case name. */
	readonly constants: Constants;
	/** Every other declaration; true when other modules see it. */
	readonly others: ReadonlyMap<string, boolean>;
	/** The options that change what an expression means, as source. */
	readonly options: readonly string[];
	/** The first letters a `DefType` line gives a type. */
	readonly typed: ReadonlySet<string>;
}

/** Every name an expression, statement or constant reads. */
export function namesIn(roots: Iterable<Node>): Path[] {
	const names: Path[] = [];
	const pending = [...roots];
	while (pending.length) {
		const node = pending.pop()! as Node | Expression | TypeRef;
		if (node.kind === 'Me') names.push(['Me']);
		if (node.kind === 'TypeRef') {
			const [first, ...rest] = (node as TypeRef).parts.map((part) => part.name);
			if (first) names.push([first, ...rest]);
			continue;
		}
		const members: string[] = [];
		let root = node as Expression;
		while (root.kind === 'MemberAccess' && root.object) {
			members.push(root.member.name);
			root = root.object;
		}
		if (root.kind === 'Name') names.push([root.name.name, ...members.reverse()]);
		else forEachChild(root, (child) => pending.push(child));
	}
	return names;
}

const slice = (source: string, node: Node) =>
	source.slice(node.span.start.offset, node.span.end.offset);

/** Each constant of a `Const` line as a line of its own. */
export function declare(
	constants: Map<string, Constant>,
	source: string,
	line: ConstDeclaration,
	global = false,
) {
	for (const node of line.declarators)
		constants.set(node.name.name.toLowerCase(), {
			global,
			at: node.span.start.offset,
			source: `${global ? 'Public ' : ''}Const ${slice(source, node)}`,
			node,
		});
}

export const lines = (constants: Iterable<Constant>) =>
	[...constants].sort((a, b) => a.at - b.at).map((c) => c.source);

export function read(module: Module, conditions: VbaLoadRequest['constants']): Entry {
	const node = parseModule(module.source, {
		moduleKind: module.kind,
		basic: module.basic === true,
		constants: conditions,
	}).module;
	const constants = new Map<string, Constant>();
	const others = new Map<string, boolean>();
	const options = ['Option Explicit'];
	const typed = new Set<string>();
	const standard = module.kind === 'standard';
	for (const member of node.members) {
		switch (member.kind) {
			case 'DefTypeStatement':
				for (const { from, to } of member.ranges)
					for (const letter of 'abcdefghijklmnopqrstuvwxyz')
						if (letter >= from.toLowerCase() && letter <= to.toLowerCase())
							if (member.type === 'Variant') typed.delete(letter);
							else typed.add(letter);
				break;
			case 'OptionBase':
			case 'OptionCompare':
				options.push(slice(module.source, member));
				break;
			case 'ConstDeclaration':
				declare(
					constants,
					module.source,
					member,
					standard && (member.scope === 'Public' || member.scope === 'Global'),
				);
				break;
			case 'EnumDeclaration': {
				const constant = {
					global: member.scope !== 'Private',
					at: member.span.start.offset,
					source: slice(module.source, member),
					node: member,
				};
				for (const item of [member, ...member.members])
					constants.set(item.name.name.toLowerCase(), constant);
				break;
			}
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
	return { module, node, constants, others, options, typed };
}
