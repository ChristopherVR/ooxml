// Numbers for everything in a merged drawing. What the stored version has keeps its number; what
// both versions gave the same number to gets the next free one, and names that have to be unique
// are made so.
import {
	type Entries,
	type Value,
	isMaster,
	isScope,
	isShapeNode,
	nodeOf,
	pathOf,
	scopeOf,
} from './merge-model';
import { compare, numeric } from './read-ids';

/** The entries of each node that is there, by path. */
export type Nodes = Map<string, Map<string, Value>>;

/** The merged entries by node; what is left of a node that is gone is dropped. */
export function nodesOf(entries: Entries): Nodes {
	const nodes: Nodes = new Map();
	for (const [key, value] of entries) {
		const node = nodeOf(key);
		const paths = nodes.get(node) ?? new Map<string, Value>();
		paths.set(pathOf(key), value);
		nodes.set(node, paths);
	}
	const ONCE = new Set(['doc', 'props', 'package', 'macros']);
	for (const [node, paths] of nodes) {
		if (ONCE.has(node)) continue;
		if (!paths.has('#tag') || (isShapeNode(node) && !nodes.get(scopeOf(node))?.has('#tag')))
			nodes.delete(node);
	}
	return nodes;
}

const posOf = (paths: ReadonlyMap<string, Value>): number => Number(paths.get('#pos') ?? 0);
/** Nodes in their order; ties are broken alike whichever version is read first. */
export const inOrder = (nodes: Nodes, list: readonly string[]): string[] =>
	[...list].sort((a, b) => posOf(nodes.get(a)!) - posOf(nodes.get(b)!) || compare(a, b));

/** Added here, not in the opened file or in the stored version. */
const isMine = (node: string): boolean => /(?:^|[/:~])mine\./.test(node);

/** The final number of every page, master, shape, style and recordset. */
export function numbersOf(nodes: Nodes): Map<string, string> {
	const ids = new Map<string, string>();
	const spaces = new Map<string, string[]>();
	for (const node of nodes.keys()) {
		const space = isShapeNode(node)
			? scopeOf(node)
			: isScope(node)
				? isMaster(node)
					? 'masters'
					: 'pages'
				: node.slice(0, node.indexOf(':'));
		if (!nodes.get(node)!.has('#id')) continue;
		const list = spaces.get(space) ?? [];
		list.push(node);
		spaces.set(space, list);
	}
	for (const list of spaces.values()) {
		const own = (node: string) => String(nodes.get(node)!.get('#id'));
		let max = list.reduce((most, node) => Math.max(most, numeric(own(node))), 0);
		const used = new Set<string>();
		for (const node of [...list].sort((a, b) => Number(isMine(a)) - Number(isMine(b)))) {
			const id = used.has(own(node)) ? String(++max) : own(node);
			used.add(id);
			ids.set(node, id);
		}
	}
	return ids;
}

/** Gives pages, masters and styles that ended up with one name another. */
export function separateNames(nodes: Nodes): void {
	const kinds = new Map<string, Set<string>>();
	const scopes = [...nodes.keys()].filter((node) => isScope(node) || node.startsWith('style:'));
	for (const node of scopes.sort((a, b) => Number(isMine(a)) - Number(isMine(b)))) {
		const value = nodes.get(node)!.get('@Name');
		if (typeof value !== 'string') continue;
		const kind = node.startsWith('style:') ? 'style' : isMaster(node) ? 'master' : 'page';
		const names = JSON.parse(value) as [string, string][];
		for (const pair of names) {
			if (pair[0] !== 'Name' && pair[0] !== 'NameU') continue;
			const used = kinds.get(kind + pair[0]) ?? new Set<string>();
			kinds.set(kind + pair[0], used);
			let name = pair[1];
			// Only what was added: a file may well hold two of one name.
			if (isMine(node)) for (let n = 2; used.has(name); n++) name = `${pair[1]}.${n}`;
			used.add(name);
			pair[1] = name;
		}
		nodes.get(node)!.set('@Name', JSON.stringify(names));
	}
}
