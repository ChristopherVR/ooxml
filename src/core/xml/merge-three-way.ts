import type { MergeOverlap } from '../text/merge-overlap';
import { mergeTextThreeWay } from '../text/merge-three-way';
import { childrenByKey, orderKeys } from './merge-order';
import {
	CONFLICT,
	MOVED,
	alignSequence,
	gather,
	pick,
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

type ChildMap = ReadonlyMap<string, Element>;
/** An element in the base, mine and theirs. */
export type ElementVersions = readonly [
	base: Element | undefined,
	local: Element | undefined,
	remote: Element | undefined,
];
/** What `nameOverlaps` returns for one merge. */
export interface OverlapNamer {
	/** Children that `merge` leaves out, while the namer merges them by itself. */
	hidden: ReadonlySet<Element>;
	/** Merges an element with `merge`, or takes the chosen one where that adds issues. */
	settle: (
		versions: ElementVersions,
		path: string,
		merge: (versions: ElementVersions, path: string) => Element | undefined,
	) => Element | undefined;
	/** The order of a list to which both versions added at one place, by the items to use. */
	order: (
		local: ChildMap,
		remote: ChildMap,
		isKeyed: (key: string) => boolean,
		path: string,
		orderOf: (local: readonly string[], remote: readonly string[]) => string[] | undefined,
	) => string[] | undefined;
	/** What the result says about choices. */
	report: () => { overlaps?: readonly MergeOverlap[] };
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
	/** The value of an attribute that both versions changed, when it says nothing a reader sees. */
	resolveAttribute?: (name: string, values: readonly (string | undefined)[]) => string | undefined;
	/** Names the element must have for itself in the part, such as a bookmark's id and name. */
	uniqueNames?: (element: Element) => readonly string[];
	/**
	 * Merges versions that add, remove, move and edit items of an `allowResize` list at once, and asks
	 * where that could double, lose or misplace one (`merge-items.ts`). Without it, a version that did
	 * more than one of them to a list stays unresolved.
	 */
	guardItems?: (roots: readonly Element[], options: XmlMergeOptions) => ItemGuard;
	/** Names overlaps that a choice can settle, and applies the choices (`merge-overlaps.ts`). */
	nameOverlaps?: (
		roots: readonly Element[],
		options: XmlMergeOptions,
		issues: string[],
	) => OverlapNamer;
	/** Settles the merged document before it is checked, such as ids nothing refers to. */
	settle?: (root: Element) => void;
}
export type XmlMergeResult =
	| {
			status: 'merged';
			xml: string;
			/** The overlaps for which a version was chosen, if there were any. */
			overlaps?: readonly MergeOverlap[];
	  }
	| {
			status: 'unresolved';
			issues: readonly string[];
			/** Every issue as an overlap to choose a version for; absent when one of them is not. */
			overlaps?: readonly MergeOverlap[];
	  };
const xml = (node: Element | undefined) => (node ? buildXml(node) : undefined);
const anyChild = (nodes: readonly Element[], found: (child: Node) => boolean) =>
	nodes.some((node) => Array.from(node.childNodes).some(found));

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
		const roots = docs.map((doc) => doc.documentElement);
		const guard = options.guardItems?.(roots, options);
		const namer = options.nameOverlaps?.(roots, options, issues);
		const copy = (node: Element) => remote.importNode(node, true) as Element;
		const fail = (path: string, problem: string): undefined => {
			issues.push(`${path}: ${problem}`);
		};
		function merge([b, l, r]: ElementVersions, path: string): Element | undefined {
			const bx = xml(b),
				lx = xml(l),
				rx = xml(r);
			guard?.checkTaken(b, l, r, lx === rx && lx !== bx, () => fail(path, MOVED));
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
				let value = pick(old?.value, left?.value, right?.value);
				if (value === CONFLICT)
					value =
						options.resolveAttribute?.(key.slice(key.indexOf('|') + 1), [
							old?.value,
							left?.value,
							right?.value,
						]) ?? value;
				const source = (right ?? left ?? old)!;
				if (value === CONFLICT) fail(path, `overlapping attribute ${key}`);
				else if (value !== undefined) out.setAttributeNS(source.namespaceURI, source.name, value);
			}
			const full = parents.map(elements);
			const hidden = namer?.hidden;
			const lists = hidden?.size
				? full.map((list) => list.filter((child) => !hidden.has(child)))
				: full;
			if (full.every((list) => list.length === 0)) {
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
				maps = parents.map((parent, at) =>
					childrenByKey(parent, lists[at]!, options, repeated, positions),
				);
			} catch {
				return fail(path, 'ambiguous element identities');
			}
			if (guard?.isMisplaced(b, lists, maps)) return fail(path, MOVED);
			const merged = new Map<string, Element>();
			for (const key of new Set(maps.flatMap((map) => [...map.keys()]))) {
				const [was, left, right] = maps.map((map) => map.get(key));
				const place = `${path}/${key}`;
				const node = settle([was, left, right], place);
				if (node) merged.set(key, node);
			}
			const [first, second, third] = maps.map(
				(map) => new Map([...map].filter(([key]) => merged.has(key))),
			);
			const isKeyed = (key: string) => Boolean(options.keyElement?.(merged.get(key)!, out));
			// An item that a version removed is here because the other was chosen: an addition.
			const kept = [...first!.keys()].filter((key) => second!.has(key) && third!.has(key));
			const orderOf = (left: readonly string[], right: readonly string[]) =>
				orderKeys(kept, left, right, isKeyed, (key) => options.childOrder?.(merged.get(key)!, out));
			const order =
				orderOf([...second!.keys()], [...third!.keys()]) ??
				namer?.order(second!, third!, isKeyed, path, orderOf);
			if (!order) return fail(path, 'incompatible element order');
			for (const key of order) out.appendChild(merged.get(key)!);
			if (guard?.hasNewWord(parents, out)) return fail(path, 'overlapping text changes');
			return out;
		}
		const settle = (versions: ElementVersions, path: string) =>
			namer ? namer.settle(versions, path, merge) : merge(versions, path);
		const root = settle(
			[base.documentElement, local.documentElement, remote.documentElement],
			'root',
		);
		if (!root || issues.length) return { status: 'unresolved', issues, ...namer?.report() };
		options.settle?.(root);
		if (guard?.isDoubled(root))
			return { status: 'unresolved', issues: ['Content would be in the document twice'] };
		remote.replaceChild(root, remote.documentElement);
		return { status: 'merged', xml: buildXml(remote), ...namer?.report() };
	} catch {
		return { status: 'unresolved', issues: ['Invalid or unsupported XML input'] };
	}
}
