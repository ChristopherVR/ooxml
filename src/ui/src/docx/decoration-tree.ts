/**
 * Decoration sets for long documents. ProseMirror's view (1.43, pinned) does two things in time
 * proportional to the number of top-level nodes times the number of decorations: building a set
 * (each top-level node scans every decoration for its own) and handing each top-level node its
 * share on every redraw (each one scans every decoration on the top level). One node decoration
 * per paragraph made both quadratic: tens of milliseconds a keystroke at 3,000 paragraphs.
 *
 * These helpers build the same tree in one sorted pass and look children up without that scan.
 * They read the set's internal `local` and `children` arrays, which the pinned version has; where
 * they are missing, both fall back to ProseMirror's own behaviour. `decoration-tree.test.ts`
 * checks the result against `DecorationSet.create` and the plain lookup.
 *
 * @module docx/decoration-tree
 */
import type { Node } from 'prosemirror-model';
import { DecorationSet, type Decoration } from 'prosemirror-view';

type Children = (number | DecorationSet)[];
interface SetInternals {
	readonly local: readonly Decoration[];
	readonly children: Children;
}
interface DecorationInternals {
	readonly inline: boolean;
	readonly widget: boolean;
	copy(from: number, to: number): Decoration;
}

const SetConstructor = DecorationSet as unknown as new (
	local: Decoration[],
	children: Children,
) => DecorationSet;
const setInternals = (set: DecorationSet) => set as unknown as Partial<SetInternals>;
const decorationInternals = (decoration: Decoration) =>
	decoration as unknown as DecorationInternals;

const probe = setInternals(DecorationSet.empty);
const supported = Array.isArray(probe.local) && Array.isArray(probe.children);

const byPos = (a: Decoration, b: Decoration) => a.from - b.from || a.to - b.to;

/** Whether `create` keeps `decoration` on the top level beside the node at `start`..`end`. */
function fitsTopLevel(decoration: Decoration, start: number, end: number): boolean {
	const { inline, widget } = decorationInternals(decoration);
	if (widget) return true;
	if (inline) return decoration.from < decoration.to;
	return decoration.from === start && decoration.to === end;
}

/**
 * `DecorationSet.create(doc, decorations)`, in one sorted pass over the document's top-level
 * nodes. A decoration `create` would drop (a node decoration not covering exactly one node, an
 * empty inline one) hands the whole build to `create`.
 */
export function createDecorationSet(doc: Node, decorations: Decoration[]): DecorationSet {
	if (!supported) return DecorationSet.create(doc, decorations);
	const sorted = decorations.slice().sort(byPos);
	const local: Decoration[] = [];
	const children: Children = [];
	let next = 0;
	let valid = true;
	doc.forEach((child, start) => {
		const end = start + child.nodeSize;
		let inside: Decoration[] | undefined;
		for (; next < sorted.length && sorted[next]!.from < end; next++) {
			const decoration = sorted[next]!;
			if (decoration.from > start && decoration.to < end && !child.isLeaf) {
				(inside ??= []).push(
					decorationInternals(decoration).copy(
						decoration.from - start - 1,
						decoration.to - start - 1,
					),
				);
				continue;
			}
			if (!fitsTopLevel(decoration, start, end)) valid = false;
			local.push(decoration);
		}
		if (!inside) return;
		const subtree = DecorationSet.create(child, inside);
		if (subtree !== DecorationSet.empty) children.push(start, end, subtree);
	});
	for (; next < sorted.length; next++) {
		const decoration = sorted[next]!;
		if (!fitsTopLevel(decoration, doc.content.size, doc.content.size)) valid = false;
		local.push(decoration);
	}
	if (!valid) return DecorationSet.create(doc, decorations);
	return local.length || children.length
		? new SetConstructor(local, children)
		: DecorationSet.empty;
}

/**
 * `set.remove(stale)`, for decorations `find` returned. ProseMirror compares each decoration to
 * remove with every top-level one by value, attributes included: thousands of comparisons a
 * paragraph when each holds a node decoration. `find` copies a top-level decoration keeping its
 * type object, so those are matched by type and range instead; nested ones go to `remove`, which
 * finds them through the child they lie in.
 */
export function removeDecorations(set: DecorationSet, stale: readonly Decoration[]): DecorationSet {
	if (!stale.length) return set;
	if (!supported) return set.remove([...stale]);
	const { local = [], children = [] } = setInternals(set);
	const types = new Map<unknown, Decoration[]>();
	for (const decoration of stale) {
		const type = (decoration as unknown as { type: unknown }).type;
		const same = types.get(type);
		if (same) same.push(decoration);
		else types.set(type, [decoration]);
	}
	const removed = new Set<Decoration>();
	const kept = local.filter((decoration) => {
		const match = types
			.get((decoration as unknown as { type: unknown }).type)
			?.find((gone) => gone.from === decoration.from && gone.to === decoration.to);
		if (match) removed.add(match);
		return !match;
	});
	const rest = stale.filter((decoration) => !removed.has(decoration));
	const trimmed =
		kept.length === local.length
			? set
			: kept.length || children.length
				? new SetConstructor(kept, children)
				: DecorationSet.empty;
	return rest.length ? trimmed.remove(rest) : trimmed;
}

/**
 * `set`, giving each top-level node its decorations from the nested ones alone. The view asks
 * for them by scanning the top-level decorations for inline ones that reach into the node; a set
 * whose top level holds only node and widget decorations (one per paragraph, say) has none, so
 * the scan is skipped. A set with inline decorations on the top level is returned as it is.
 */
export function withChildLookup(set: DecorationSet): DecorationSet {
	if (!supported || set === DecorationSet.empty) return set;
	const { local = [], children = [] } = setInternals(set);
	if (local.some((decoration) => decorationInternals(decoration).inline)) return set;
	const below = children.length ? new SetConstructor([], children) : DecorationSet.empty;
	const lookup = Object.create(set) as DecorationSet;
	lookup.forChild = (offset, node) => below.forChild(offset, node);
	return lookup;
}
