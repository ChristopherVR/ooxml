import { mergeTextThreeWay } from '../text/merge-three-way';
import { wordsOf } from '../text/words';
import {
	CONFLICT,
	alignSequence,
	bump,
	gather,
	mayMisplace,
	pick,
	sameList,
} from './merge-sequence';
import { buildXml, elements, parseXml } from './xml';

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
	/** Settles the merged document before it is checked, such as ids nothing refers to. */
	settle?: (root: Element) => void;
}
export type XmlMergeResult =
	| { status: 'merged'; xml: string }
	| { status: 'unresolved'; issues: readonly string[] };
const tag = (node: Element) => `${node.namespaceURI ?? ''}|${node.localName ?? node.tagName}`;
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
		if (!explicit && repeated.has(name) && !options.allowPositional?.(parent))
			throw new Error('Ambiguous repeated elements');
		const key = explicit ? `${name}@${explicit}` : `${name}#${positions.get(child) ?? index}`;
		if (result.has(key)) throw new Error('Duplicate element identity');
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
	for (const sequence of [local, remote]) addSequence(sequence);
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

/** What stands for an element wherever it is: its unique names, and its text if it can move. */
function traces(child: Element, options: XmlMergeOptions): string[] {
	const names = (options.uniqueNames?.(child) ?? []).map((name) => `name ${name}`);
	const text =
		options.allowResize?.(child.parentNode as Element, child) && child.textContent?.trim();
	return text ? [...names, `text ${tag(child)} ${text}`] : names;
}

const isProperties = (node: Element): boolean => /Pr$/u.test(node.localName ?? node.tagName);

/** Whether there is something in `node` but formatting: text, or an element such as a picture. */
function hasContent(node: Element, options: XmlMergeOptions): boolean {
	if (node.textContent?.trim()) return true;
	return elements(node).some((child) => {
		if (isProperties(child)) return false;
		if (elements(child).length) return hasContent(child, options);
		return child.attributes.length > 0 && !options.uniqueNames?.(child).length;
	});
}

/** The words of an item, whatever runs they are split over. */
function itemWords(item: Element): string[] {
	const read = (node: Element): string =>
		elements(node)
			.map((child) => {
				if (isProperties(child)) return '';
				// A tab or a line break, for example.
				const text = elements(child).length ? read(child) : child.textContent || '\n';
				return child.localName === 'p' ? `${text}\n` : text;
			})
			.join('');
	return wordsOf(read(item));
}

/** What a document holds: how often each trace, and how many items each list has. */
function inventory(root: Element, options: XmlMergeOptions) {
	const counts = new Map<string, number>();
	const lists = new Map<string, number[]>();
	const open = [root];
	for (let parent = open.pop(); parent; parent = open.pop()) {
		const sizes = new Map<string, number>();
		for (const child of elements(parent)) {
			open.push(child);
			for (const trace of traces(child, options)) bump(counts, trace);
			if (options.allowResize?.(parent, child)) bump(sizes, tag(child));
		}
		for (const [name, size] of sizes) gather(lists, name, size);
	}
	return { counts, lists };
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
		const holds = docs.map((doc) => inventory(doc.documentElement, options));
		/** Whether a version may have more items of a kind in some list than the base. */
		const grown = holds.map(({ lists }) => (name: string) => {
			const [sizes, before] = [lists.get(name) ?? [], holds[0]!.lists.get(name) ?? []];
			return sizes.length !== before.length || sizes.some((size, at) => size > before[at]!);
		});
		/** The kinds of item of which a version has a new text: one that both took out, perhaps. */
		const rewritten = new Set(
			holds.flatMap(({ counts }) =>
				[...counts.keys()]
					.filter((trace) => trace.startsWith('text ') && !holds[0]!.counts.has(trace))
					.map((trace) => trace.split(' ')[1]!),
			),
		);
		/**
		 * How many items without a key and of those kinds `node` has, not inside one another. One
		 * without content does not count: Word keeps an empty paragraph where the last one of a cell went.
		 */
		const loose = (node: Element | undefined): number =>
			(node ? elements(node) : []).reduce(
				(sum, child) =>
					sum +
					(!options.allowResize?.(node!, child)
						? loose(child)
						: Number(
								rewritten.has(tag(child)) &&
									!options.keyElement?.(child, node!) &&
									hasContent(child, options),
							)),
				0,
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
			// An item itself taken out by both is checked with its list.
			const inList = !l && b && options.allowResize?.(b.parentNode as Element, b);
			if (lx === rx && lx !== bx && rewritten.size && !inList && loose(l) < loose(b))
				fail(path, 'an item may have moved');
			const isItem =
				b?.parentNode?.nodeType === 1 && options.allowResize?.(b.parentNode as Element, b);
			if (
				b &&
				isItem &&
				l &&
				r &&
				rewritten.has(tag(b)) &&
				hasContent(b, options) &&
				!hasContent(l, options) &&
				!hasContent(r, options)
			)
				fail(path, 'an item may have moved');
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
				const problem = alignSequence(rows, positions, options.allowResize?.(b, sample) === true);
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
			for (const name of new Set(lists.flat().map(tag))) {
				const sample = groups.flatMap((group) => group.get(name) ?? [])[0]!;
				if (!options.allowResize?.(b, sample)) continue;
				const keyed = (key: string) => key.startsWith(`${name}@`);
				const keys = maps.map((map) =>
					[...map].flatMap(([key, child]) => (tag(child) === name ? [key] : [])),
				);
				const moved = (version: number, key: string, added: readonly string[], lost: boolean) =>
					added.some((other) => !keyed(key) || !keyed(other)) ||
					traces(maps[0]!.get(key)!, options).some(
						(trace) => holds[version]!.counts.get(trace)! >= holds[0]!.counts.get(trace)!,
					) ||
					(!keyed(key) && ((lost && rewritten.has(name)) || grown[version]!(name)));
				if (mayMisplace(keys, moved)) return fail(path, 'an item may have moved');
			}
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
			// A word can be split over runs, of which each changed another.
			if (isItem) {
				const known = new Set(parents.flatMap(itemWords));
				if (itemWords(out).some((word) => !known.has(word)))
					return fail(path, 'overlapping text changes');
			}
			return out;
		}
		const root = merge(base.documentElement, local.documentElement, remote.documentElement, 'root');
		if (!root || issues.length) return { status: 'unresolved', issues };
		options.settle?.(root);
		// A paragraph both moved, into different cells for example, would be there twice.
		for (const [trace, count] of inventory(root, options).counts) {
			const [before, left, right] = holds.map(({ counts }) => counts.get(trace) ?? 0);
			const named = trace.startsWith('name ');
			// In neither version: the words of an item both edited, put together where it is, or a name
			// that was settled.
			if (!left && !right && (!named || count === 1)) continue;
			const both = named ? 0 : left! + right! - before!;
			if (count > Math.max(left!, right!, both))
				return { status: 'unresolved', issues: ['Content would be in the document twice'] };
		}
		remote.replaceChild(root, remote.documentElement);
		return { status: 'merged', xml: buildXml(remote) };
	} catch {
		return { status: 'unresolved', issues: ['Invalid or unsupported XML input'] };
	}
}
