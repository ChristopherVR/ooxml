import { bump, sameList, tag } from './merge-sequence';
import type { XmlMergeOptions } from './merge-three-way';

/** The children of an element by their identity; `children` are those that take part in the merge. */
export function childrenByKey(
	parent: Element,
	children: readonly Element[],
	options: XmlMergeOptions,
	repeated: Set<string>,
	positions: ReadonlyMap<Element, string>,
): Map<string, Element> {
	const result = new Map<string, Element>();
	const counts = new Map<string, number>();
	for (const child of children) {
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
export function orderKeys(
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
