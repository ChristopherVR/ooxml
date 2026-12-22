import { mergeTextThreeWay } from '../text/merge-three-way';
import { alignSequence, mayMisplace } from './merge-sequence';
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
		counts.set(name, index + 1);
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
	const same = (a: readonly string[], b: readonly string[]) =>
		a.length === b.length && a.every((key, index) => key === b[index]);
	if (same(base, local)) return [...remote];
	if (same(base, remote) || same(local, remote)) return [...local];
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
				degree.set(next, degree.get(next)! + 1);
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

/** What a document holds: how often each trace, and how many items each list has. */
function inventory(root: Element, options: XmlMergeOptions) {
	const counts = new Map<string, number>();
	const lists = new Map<string, number[]>();
	const open = [root];
	for (let parent = open.pop(); parent; parent = open.pop()) {
		const sizes = new Map<string, number>();
		for (const child of elements(parent)) {
			open.push(child);
			for (const trace of traces(child, options)) counts.set(trace, (counts.get(trace) ?? 0) + 1);
			if (options.allowResize?.(parent, child))
				sizes.set(tag(child), (sizes.get(tag(child)) ?? 0) + 1);
		}
		for (const [name, size] of sizes) {
			if (!lists.has(name)) lists.set(name, []);
			lists.get(name)!.push(size);
		}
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
	if (localXml === remoteXml || baseXml === remoteXml) return { status: 'merged', xml: localXml };
	if (baseXml === localXml) return { status: 'merged', xml: remoteXml };
	const issues: string[] = [];
	try {
		const base = parseXml(baseXml, { warningsAsErrors: true });
		const local = parseXml(localXml, { warningsAsErrors: true });
		const remote = parseXml(remoteXml, { warningsAsErrors: true });
		const holds = [base, local, remote].map((doc) => inventory(doc.documentElement, options));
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
		/** How many items without a key and of those kinds `node` has, not inside one another. */
		const loose = (node: Element | undefined): number =>
			(node ? elements(node) : []).reduce(
				(sum, child) =>
					sum +
					(!options.allowResize?.(node!, child)
						? loose(child)
						: Number(rewritten.has(tag(child)) && !options.keyElement?.(child, node!))),
				0,
			);
		const copy = (node: Element) => remote.importNode(node, true) as Element;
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
				issues.push(`${path}: an item may have moved`);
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
			if (!b || !l || !r || tag(b) !== tag(l) || tag(b) !== tag(r)) {
				issues.push(`${path}: overlapping structural changes`);
				return undefined;
			}
			const out = remote.createElementNS(r.namespaceURI, r.tagName);
			const attrs = (node: Element) =>
				new Map(
					Array.from(node.attributes).map((a) => [
						`${a.namespaceURI ?? ''}|${a.localName ?? a.name}`,
						a,
					]),
				);
			const ba = attrs(b),
				la = attrs(l),
				ra = attrs(r);
			for (const key of new Set([...ba.keys(), ...la.keys(), ...ra.keys()])) {
				const old = ba.get(key)?.value,
					left = la.get(key)?.value,
					right = ra.get(key)?.value;
				const value = left === right || right === old ? left : left === old ? right : undefined;
				if (left !== right && left !== old && right !== old) {
					issues.push(`${path}: overlapping attribute ${key}`);
					continue;
				}
				const source = ra.get(key) ?? la.get(key) ?? ba.get(key)!;
				if (value !== undefined) out.setAttributeNS(source.namespaceURI, source.name, value);
			}
			const lists = [b, l, r].map(elements);
			if (lists.every((list) => list.length === 0)) {
				if (
					[b, l, r].some((node) =>
						Array.from(node.childNodes).some(
							(child) => child.nodeType !== 3 && child.nodeType !== 4,
						),
					)
				) {
					issues.push(`${path}: non-text leaf content requires explicit preservation`);
					return undefined;
				}
				const texts = [b, l, r].map((node) => node.textContent ?? '');
				const override = options.resolveText?.(b, l, r);
				const value =
					override !== undefined
						? { status: 'merged' as const, text: override }
						: texts[1] === texts[2] || texts[0] === texts[2]
							? { status: 'merged' as const, text: texts[1]! }
							: texts[0] === texts[1]
								? { status: 'merged' as const, text: texts[2]! }
								: options.allowText?.(b)
									? mergeTextThreeWay(texts[0]!, texts[1]!, texts[2]!)
									: { status: 'unresolved' as const };
				if (value.status !== 'merged') issues.push(`${path}: overlapping text changes`);
				else if (value.text) out.appendChild(remote.createTextNode(value.text));
				return out;
			}
			if (
				[b, l, r].some((node) =>
					Array.from(node.childNodes).some(
						(child) =>
							child.nodeType !== 1 && (child.nodeType !== 3 || Boolean(child.textContent?.trim())),
					),
				)
			) {
				issues.push(`${path}: mixed content cannot be matched safely`);
				return undefined;
			}
			const repeated = new Set<string>();
			const groups = lists.map((list) => {
				const grouped = new Map<string, Element[]>();
				for (const child of list) {
					const name = tag(child),
						group = grouped.get(name) ?? [];
					group.push(child);
					grouped.set(name, group);
					if (group.length > 1) repeated.add(name);
				}
				return grouped;
			});
			const positions = new Map<Element, string>();
			const parents = [b, l, r];
			for (const name of repeated) {
				const rows = groups.map((group, i) =>
					(group.get(name) ?? []).filter((child) => !options.keyElement?.(child, parents[i]!)),
				);
				const sample = rows[0]![0] ?? rows[1]![0] ?? rows[2]![0];
				if (!sample) continue;
				const problem = alignSequence(rows, positions, options.allowResize?.(b, sample) === true);
				if (problem) {
					issues.push(
						problem === 'structural'
							? `${path}: unkeyed structural changes`
							: `${path}: reordered unkeyed elements`,
					);
					return undefined;
				}
			}
			let maps: Map<string, Element>[];
			try {
				maps = parents.map((parent) => childrenByKey(parent, options, repeated, positions));
			} catch {
				issues.push(`${path}: ambiguous element identities`);
				return undefined;
			}
			const [bm, lm, rm] = maps as [
				Map<string, Element>,
				Map<string, Element>,
				Map<string, Element>,
			];
			for (const name of new Set(lists.flat().map(tag))) {
				const sample = groups.flatMap((group) => group.get(name) ?? [])[0]!;
				if (!options.allowResize?.(b, sample)) continue;
				const keyed = (key: string) => key.startsWith(`${name}@`);
				const keys = maps.map((map) =>
					[...map].flatMap(([key, child]) => (tag(child) === name ? [key] : [])),
				);
				const moved = (version: number, key: string, added: readonly string[], lost: boolean) =>
					added.some((other) => !keyed(key) || !keyed(other)) ||
					traces(bm.get(key)!, options).some(
						(trace) => holds[version]!.counts.get(trace)! >= holds[0]!.counts.get(trace)!,
					) ||
					(!keyed(key) && ((lost && rewritten.has(name)) || grown[version]!(name)));
				if (mayMisplace(keys, moved)) {
					issues.push(`${path}: an item may have moved`);
					return undefined;
				}
			}
			const merged = new Map<string, Element>();
			for (const key of new Set([...bm.keys(), ...lm.keys(), ...rm.keys()])) {
				const node = merge(bm.get(key), lm.get(key), rm.get(key), `${path}/${key}`);
				if (node) merged.set(key, node);
			}
			const surviving = (map: Map<string, Element>) =>
				[...map.keys()].filter((key) => merged.has(key));
			const order = orderKeys(
				surviving(bm),
				surviving(lm),
				surviving(rm),
				(key) => Boolean(options.keyElement?.(merged.get(key)!, out)),
				(key) => options.childOrder?.(merged.get(key)!, out),
			);
			if (!order) {
				issues.push(`${path}: incompatible element order`);
				return undefined;
			}
			for (const key of order) out.appendChild(merged.get(key)!);
			return out;
		}
		const root = merge(base.documentElement, local.documentElement, remote.documentElement, 'root');
		if (!root || issues.length) return { status: 'unresolved', issues };
		options.settle?.(root);
		// A paragraph both moved, into different cells for example, would be there twice.
		for (const [trace, count] of inventory(root, options).counts) {
			const [before, left, right] = holds.map(({ counts }) => counts.get(trace) ?? 0);
			const both = trace.startsWith('name ') ? 0 : left! + right! - before!;
			if (count > Math.max(left!, right!, both))
				return { status: 'unresolved', issues: ['Content would be in the document twice'] };
		}
		remote.replaceChild(root, remote.documentElement);
		return { status: 'merged', xml: buildXml(remote) };
	} catch {
		return { status: 'unresolved', issues: ['Invalid or unsupported XML input'] };
	}
}
