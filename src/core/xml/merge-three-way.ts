import { mergeTextThreeWay } from '../text/merge-three-way';
import {
	CONFLICT,
	alignSequence,
	bump,
	gather,
	pick,
	sameList,
	tag,
	type AlignmentGuard,
} from './merge-sequence';
import { buildXml, elements, parseXml } from './xml';

/** What `guardItems` returns for one merge. */
export interface ItemGuard extends AlignmentGuard {
	/** Calls `report` when an item that both versions took out of `base` may be somewhere else. */
	checkTaken: (
		base: Element | undefined,
		local: Element | undefined,
		remote: Element | undefined,
		isSameChange: boolean,
		report: () => void,
	) => void;
	/** Whether an item of one of the lists may have moved; `maps` are their items by identity. */
	isMisplaced: (
		base: Element,
		lists: readonly (readonly Element[])[],
		maps: readonly ReadonlyMap<string, Element>[],
	) => boolean;
	/** Whether the merged item has a word that none of its versions has. */
	hasNewWord: (versions: readonly Element[], merged: Element) => boolean;
	/** Whether the merged document has something more often than its versions allow. */
	isDoubled: (root: Element) => boolean;
}

export interface XmlMergeOptions {
	keyElement?: (element: Element, parent: Element) => string | undefined;
	/** Singleton child position; equal positions are mutually exclusive alternatives. */
	childOrder?: (element: Element, parent: Element) => number | undefined;
	allowPositional?: (parent: Element) => boolean;
	/** Permit uniquely anchored insertions and deletions in this positional list. */
	allowResize?: (parent: Element, child: Element) => boolean;
	/** A newly added formatting container can combine independent child properties. */
	propertyGroup?: (element: Element) => boolean;
	allowText?: (element: Element) => boolean;
	resolveText?: (base: Element, local: Element, remote: Element) => string | undefined;
	/** Names the element must have for itself in the part, such as a bookmark's id and name. */
	uniqueNames?: (element: Element) => readonly string[];
	/**
	 * Merges versions that add, remove, move and edit items of an `allowResize` list at once, and asks
	 * where that could double, lose or misplace one (`merge-items.ts`). Without it, a version that did
	 * more than one of them to a list stays unresolved.
	 */
	guardItems?: (roots: readonly Element[], options: XmlMergeOptions) => ItemGuard;
	/** Settles the merged document before it is checked, such as ids nothing refers to. */
	settle?: (root: Element) => void;
}
export type XmlMergeResult =
	| { status: 'merged'; xml: string }
	| { status: 'unresolved'; issues: readonly string[] };
const xml = (node: Element | undefined) => (node ? buildXml(node) : undefined);
const anyChild = (nodes: readonly Element[], found: (child: Node) => boolean) =>
	nodes.some((node) => Array.from(node.childNodes).some(found));

function childrenByKey(
	parent: Element,
	options: XmlMergeOptions,
	repeated: Set<string>,
	positions: ReadonlyMap<Element, string>,
): Map<string, Element> {
	const result = new Map<string, Element>();
	const counts = new Map<string, number>();
	for (const child of elements(parent)) {
		const name = tag(child),
			explicit = options.keyElement?.(child, parent);
		const index = counts.get(name) ?? 0;
		bump(counts, name);
		const key = explicit ? `${name}@${explicit}` : `${name}#${positions.get(child) ?? index}`;
		if (result.has(key) || (!explicit && repeated.has(name) && !options.allowPositional?.(parent)))
			throw new Error('Ambiguous element');
		result.set(key, child);
	}
	return result;
}

/** Combines peer and schema constraints; only keyed collections admit unconstrained ties. */
function orderKeys(
	base: readonly string[],
	local: readonly string[],
	remote: readonly string[],
	isKeyed: (key: string) => boolean,
	childOrder: (key: string) => number | undefined,
): string[] | undefined {
	if (sameList(base, local)) return [...remote];
	if (sameList(base, remote) || sameList(local, remote)) return [...local];
	// A topological union preserves both peers' independent inserts while rejecting incompatible moves.
	const keys = [...new Set([...remote, ...local])].sort();
	const edges = new Map(keys.map((key) => [key, new Set<string>()]));
	const degree = new Map(keys.map((key) => [key, 0]));
	const addSequence = (sequence: readonly string[]) => {
		for (let i = 1; i < sequence.length; i++) {
			const previous = sequence[i - 1]!,
				next = sequence[i]!;
			if (!edges.get(previous)!.has(next)) {
				edges.get(previous)!.add(next);
				bump(degree, next);
			}
		}
	};
	addSequence(local);
	addSequence(remote);
	const ranked = keys.flatMap((key) => {
		const rank = childOrder(key);
		return rank === undefined ? [] : [{ key, rank }];
	});
	if (
		ranked.some(({ rank }) => !Number.isFinite(rank)) ||
		new Set(ranked.map(({ rank }) => rank)).size !== ranked.length
	)
		return undefined;
	addSequence(ranked.sort((a, b) => a.rank - b.rank).map(({ key }) => key));
	const out: string[] = [];
	const ready = keys.filter((key) => degree.get(key) === 0);
	while (ready.length) {
		// A keyed collection admits deterministic insert order. An unkeyed sequence does not.
		if (ready.length > 1 && ready.some((key) => !isKeyed(key))) return undefined;
		const next = ready.shift()!;
		const freed: string[] = [];
		out.push(next);
		for (const key of edges.get(next)!) {
			degree.set(key, degree.get(key)! - 1);
			if (degree.get(key) === 0) freed.push(key);
		}
		// What follows an item comes first, so that a block one version added stays together.
		ready.unshift(...freed.sort());
	}
	return out.length === keys.length ? out : undefined;
}

/** Conservative namespace-aware XML merge. Product adapters explicitly admit positional lists. */
export function mergeXmlThreeWay(
	baseXml: string,
	localXml: string,
	remoteXml: string,
	options: XmlMergeOptions = {},
): XmlMergeResult {
	const only = pick(baseXml, localXml, remoteXml);
	if (only !== CONFLICT) return { status: 'merged', xml: only };
	const issues: string[] = [];
	try {
		const docs = [baseXml, localXml, remoteXml].map((source) =>
			parseXml(source, { warningsAsErrors: true }),
		) as [Document, Document, Document];
		const [base, local, remote] = docs;
		const guard = options.guardItems?.(
			docs.map((doc) => doc.documentElement),
			options,
		);
		const copy = (node: Element) => remote.importNode(node, true) as Element;
		const fail = (path: string, problem: string): undefined => {
			issues.push(`${path}: ${problem}`);
		};
		function merge(
			b: Element | undefined,
			l: Element | undefined,
			r: Element | undefined,
			path: string,
		): Element | undefined {
			const bx = xml(b),
				lx = xml(l),
				rx = xml(r);
			guard?.checkTaken(b, l, r, lx === rx && lx !== bx, () =>
				fail(path, 'an item may have moved'),
			);
			if (lx === rx || bx === rx) return l ? copy(l) : undefined;
			if (bx === lx) return r ? copy(r) : undefined;
			if (!b && l && r && tag(l) === tag(r) && !elements(l).length && !elements(r).length) {
				const resolved = options.resolveText?.(r, l, r);
				if (resolved !== undefined) {
					const node = copy(r);
					node.textContent = resolved;
					return node;
				}
			}
			if (!b && l && r && tag(l) === tag(r) && options.propertyGroup?.(l))
				b = base.createElementNS(l.namespaceURI, l.tagName);
			if (!b || !l || !r || tag(b) !== tag(l) || tag(b) !== tag(r))
				return fail(path, 'overlapping structural changes');
			const out = remote.createElementNS(r.namespaceURI, r.tagName);
			const attrs = (node: Element) =>
				new Map(
					Array.from(node.attributes).map((a) => [
						`${a.namespaceURI ?? ''}|${a.localName ?? a.name}`,
						a,
					]),
				);
			const parents = [b, l, r];
			const owned = parents.map(attrs);
			for (const key of new Set(owned.flatMap((map) => [...map.keys()]))) {
				const [old, left, right] = owned.map((map) => map.get(key));
				const value = pick(old?.value, left?.value, right?.value);
				const source = (right ?? left ?? old)!;
				if (value === CONFLICT) fail(path, `overlapping attribute ${key}`);
				else if (value !== undefined) out.setAttributeNS(source.namespaceURI, source.name, value);
			}
			const lists = parents.map(elements);
			if (lists.every((list) => list.length === 0)) {
				if (anyChild(parents, (child) => child.nodeType !== 3 && child.nodeType !== 4))
					return fail(path, 'non-text leaf content requires explicit preservation');
				const texts = parents.map((node) => node.textContent ?? '') as [string, string, string];
				let text = options.resolveText?.(b, l, r) ?? pick(...texts);
				if (text === CONFLICT && options.allowText?.(b)) {
					const combined = mergeTextThreeWay(...texts);
					if (combined.status === 'merged') text = combined.text;
				}
				if (text === CONFLICT) fail(path, 'overlapping text changes');
				else if (text) out.appendChild(remote.createTextNode(text));
				return out;
			}
			if (
				anyChild(
					parents,
					(child) =>
						child.nodeType !== 1 && (child.nodeType !== 3 || Boolean(child.textContent?.trim())),
				)
			)
				return fail(path, 'mixed content cannot be matched safely');
			const repeated = new Set<string>();
			const groups = lists.map((list) => {
				const grouped = new Map<string, Element[]>();
				for (const child of list)
					if (gather(grouped, tag(child), child).length > 1) repeated.add(tag(child));
				return grouped;
			});
			const positions = new Map<Element, string>();
			for (const name of repeated) {
				const rows = groups.map((group, i) =>
					(group.get(name) ?? []).filter((child) => !options.keyElement?.(child, parents[i]!)),
				);
				const sample = rows[0]![0] ?? rows[1]![0] ?? rows[2]![0];
				if (!sample) continue;
				const problem = alignSequence(
					rows,
					positions,
					options.allowResize?.(b, sample) === true,
					guard,
				);
				if (problem)
					return fail(
						path,
						problem === 'structural' ? 'unkeyed structural changes' : 'reordered unkeyed elements',
					);
			}
			let maps: Map<string, Element>[];
			try {
				maps = parents.map((parent) => childrenByKey(parent, options, repeated, positions));
			} catch {
				return fail(path, 'ambiguous element identities');
			}
			if (guard?.isMisplaced(b, lists, maps)) return fail(path, 'an item may have moved');
			const merged = new Map<string, Element>();
			for (const key of new Set(maps.flatMap((map) => [...map.keys()]))) {
				const [was, left, right] = maps.map((map) => map.get(key));
				const node = merge(was, left, right, `${path}/${key}`);
				if (node) merged.set(key, node);
			}
			const [first, second, third] = maps.map((map) =>
				[...map.keys()].filter((key) => merged.has(key)),
			);
			const order = orderKeys(
				first!,
				second!,
				third!,
				(key) => Boolean(options.keyElement?.(merged.get(key)!, out)),
				(key) => options.childOrder?.(merged.get(key)!, out),
			);
			if (!order) return fail(path, 'incompatible element order');
			for (const key of order) out.appendChild(merged.get(key)!);
			if (guard?.hasNewWord(parents, out)) return fail(path, 'overlapping text changes');
			return out;
		}
		const root = merge(base.documentElement, local.documentElement, remote.documentElement, 'root');
		if (!root || issues.length) return { status: 'unresolved', issues };
		options.settle?.(root);
		if (guard?.isDoubled(root))
			return { status: 'unresolved', issues: ['Content would be in the document twice'] };
		remote.replaceChild(root, remote.documentElement);
		return { status: 'merged', xml: buildXml(remote) };
	} catch {
		return { status: 'unresolved', issues: ['Invalid or unsupported XML input'] };
	}
}
