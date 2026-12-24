// Decides, entry by entry, what a merge of saved drawings takes from which version. What only one
// version changed is taken; what both changed becomes a unit for which a version is chosen. A unit
// grows until every mix of choices gives a whole drawing: when one side of it lacks something that
// an entry elsewhere needs (a shape, a style, a layer), that entry joins the unit.
import type { OverlapLevel } from '../../text/merge-overlap';
import { type Edge, edgesOf } from './merge-edges';
import {
	type Entries,
	type Value,
	isMaster,
	isScope,
	isShapeNode,
	keyOf,
	nodeOf,
	pathOf,
	presenceOf,
	refIn,
	sameValue,
	scopeOf,
} from './merge-model';
import { mergeLabel } from './merge-text';
import { type ShapeFacts, type Versions, isSilent, shapeFacts, unitOf } from './merge-units';

/** Entries that go together: the version is chosen for all of them at once. */
export interface MergeUnit {
	/** The nodes that are in it whole, and the units of others; the first says where it is. */
	elements: string[];
	keys: string[];
}
export interface MergePlan {
	/** Entries that need no choice. */
	settled: Entries;
	units: MergeUnit[];
}

const FRAME = /^c\/(?:(?:Pin|Begin|End)[XY]|Angle|Flip[XY])$/;

/** Disjoint sets of the elements that have to be decided together. */
class Groups {
	readonly #up = new Map<string, string>();
	readonly #hot = new Set<string>();
	/** Counts what was joined, to know when nothing changes any more. */
	changes = 0;
	find(element: string): string {
		let root = element;
		for (let up = this.#up.get(root); up !== undefined; up = this.#up.get(root)) root = up;
		for (let at = element; at !== root;) {
			const next = this.#up.get(at)!;
			this.#up.set(at, root);
			at = next;
		}
		return root;
	}
	heat(element: string): void {
		const root = this.find(element);
		if (this.#hot.has(root)) return;
		this.#hot.add(root);
		this.changes++;
	}
	/** Whether a choice decides on the element. */
	isHot(element: string): boolean {
		return this.#hot.has(this.find(element));
	}
	join(a: string, b: string): void {
		this.heat(a);
		this.heat(b);
		const [x, y] = [this.find(a), this.find(b)];
		if (x === y) return;
		this.#up.set(y, x);
		this.changes++;
	}
}

/** What the two versions make of an entry without a choice, or that it needs one. */
function settle(
	key: string,
	[base, mine, theirs]: Versions,
): { value: Value | undefined } | undefined {
	const [b, l, r] = [base, mine, theirs].map(({ entries }) => entries.get(key));
	if (sameValue(l, r)) return { value: r };
	if (sameValue(l, b)) return { value: r };
	if (sameValue(r, b)) return { value: l };
	if (isSilent(key)) return { value: r ?? l };
	if (pathOf(key) === 'x/Text#0' && [b, l, r].every((v) => typeof v === 'object')) {
		const [x, y, z] = [b, l, r].map((v) => (v as { xml?: string }).xml ?? '');
		const xml = mergeLabel(x!, y!, z!);
		if (xml !== undefined) return { value: { ...(r as object), xml } as Value };
	}
	return undefined;
}

export function planMerge(versions: Versions, level: OverlapLevel): MergePlan {
	const [base, mine, theirs] = versions;
	const sides = [mine, theirs] as const;
	const all = new Set([...base.entries.keys(), ...mine.entries.keys(), ...theirs.entries.keys()]);
	const auto: Entries = new Map();
	const conflicts = new Set<string>();
	for (const key of all) {
		const result = settle(key, versions);
		if (!result) conflicts.add(key);
		else if (result.value !== undefined) auto.set(key, result.value);
	}
	const has = (index: 0 | 1, key: string): boolean => sides[index].entries.has(key);
	const isIn = (index: 0 | 1, node: string): boolean => has(index, presenceOf(node));
	const oneSided = (node: string): boolean => isIn(0, node) !== isIn(1, node);
	const changedIn = (index: 0 | 1, key: string): boolean =>
		!sameValue(sides[index].entries.get(key), base.entries.get(key));
	// Where something is among others does not matter once it is gone.
	for (const key of conflicts)
		if (pathOf(key) === '#pos' && oneSided(nodeOf(key))) conflicts.delete(key);
	for (const key of extraConflicts(all, versions, changedIn)) conflicts.add(key);

	const byShape = new Map<string, string[]>();
	for (const key of conflicts) {
		const node = nodeOf(key);
		if (isShapeNode(node)) byShape.set(node, [...(byShape.get(node) ?? []), key]);
	}
	const facts = new Map<string, ShapeFacts>();
	const factsOf = (node: string): ShapeFacts => {
		let found = facts.get(node);
		if (!found) facts.set(node, (found = shapeFacts(node, byShape.get(node) ?? [], versions)));
		return found;
	};

	const pages = [...all]
		.filter((key) => pathOf(key) === '#tag')
		.map(nodeOf)
		.filter((node) => isScope(node) && !isMaster(node));

	const isRegrouped = (node: string): boolean =>
		mine.entries.get(keyOf(node, '#parent')) !== theirs.entries.get(keyOf(node, '#parent'));

	/** Nodes that are decided on as a whole. */
	const whole = new Set<string>();
	// Shapes that became instances of different masters have no cell in common.
	for (const key of conflicts)
		if (isShapeNode(nodeOf(key)) && /^@(?:Master|MasterShape|Type)$/.test(pathOf(key)))
			whole.add(nodeOf(key));
	const elementOf = (key: string): string => {
		const node = nodeOf(key);
		if (isShapeNode(node) || isScope(node)) {
			const scope = scopeOf(node);
			if (whole.has(scope) || oneSided(scope)) return scope;
			if (isShapeNode(node) && (whole.has(node) || oneSided(node))) return node;
			// A place among others counts in the group that a shape is in.
			if (isShapeNode(node) && pathOf(key) === '#pos' && isRegrouped(node))
				return `${node}|position`;
			return unitOf(key, isShapeNode(node) ? factsOf(node) : undefined);
		}
		if (level === 'part' && node !== 'macros') return 'doc|settings';
		return unitOf(key);
	};
	const edges = [0, 1].map((index) =>
		edgesOf(sides[index]!, (key) => changedIn(index as 0 | 1, key) && !isSilent(key)),
	) as [Edge[], Edge[]];

	for (;;) {
		const known = whole.size;
		const groups = new Groups();
		for (const key of conflicts) {
			const node = nodeOf(key);
			if (level !== 'fine' && isShapeNode(node) && pathOf(key) !== '#pos')
				whole.add(level === 'part' ? scopeOf(node) : node);
			if (level === 'part' && isScope(node) && pathOf(key) !== '#pos') whole.add(node);
		}
		for (const key of conflicts) groups.heat(elementOf(key));
		for (let before = -1; before !== groups.changes;) {
			before = groups.changes;
			joinDependents(groups);
			const last = keepPages(groups);
			for (const page of last) groups.join(last[0]!, page);
		}
		const units = whole.size === known ? collect(groups) : undefined;
		if (!units) continue;
		const looped = [0, 1].flatMap((index) => cycles(auto, units, sides[index]!.entries));
		if (looped.every((scope) => whole.has(scope)))
			return { settled: withoutUnits(auto, units), units };
		for (const scope of looped) {
			whole.add(scope);
			conflicts.add(presenceOf(scope));
		}
	}

	function joinDependents(groups: Groups): void {
		for (let before = -1; before !== groups.changes;) {
			before = groups.changes;
			for (const index of [0, 1] as const) {
				const [here, away] = [sides[index], sides[index === 0 ? 1 : 0]];
				for (const { key, target } of edges[index]) {
					// Only what the other version lacks can be missing in the end.
					if (away.entries.has(target)) continue;
					const [from, to] = [elementOf(key), elementOf(target)];
					if (groups.find(from) === groups.find(to) && groups.isHot(from)) continue;
					const value = here.entries.get(key);
					const isUsed = groups.isHot(from) || auto.get(key) === value;
					const kept = away.entries.get(key);
					if (groups.isHot(to)) {
						// It comes and goes with a choice, and with it what the other version took away along
						// with it: members of a group, the glue of a connector.
						const dropped = base.entries.has(target) && !sameValue(kept, value);
						if (dropped || (isUsed && !sameValue(kept, value))) groups.join(to, from);
					} else if (!auto.has(target) && isUsed && !sameValue(kept, value)) groups.join(to, from);
				}
			}
		}
	}

	/** Pages that may all be gone: two versions can each have deleted the pages the other kept. */
	function keepPages(groups: Groups): string[] {
		const isFront = (page: string) =>
			sides.every(({ entries }) => {
				const flag = entries.get(keyOf(page, '@Background'));
				return flag === undefined || flag === '0';
			});
		if (pages.some((page) => auto.has(presenceOf(page)) && isFront(page) && !groups.isHot(page)))
			return [];
		if (pages.some((page) => isIn(0, page) && isIn(1, page) && isFront(page))) return [];
		return pages.filter(oneSided);
	}

	function collect(groups: Groups): MergeUnit[] {
		const units = new Map<string, { elements: Set<string>; keys: string[] }>();
		const add = (key: string): void => {
			const element = elementOf(key);
			if (!groups.isHot(element)) return;
			const root = groups.find(element);
			const unit = units.get(root) ?? { elements: new Set<string>(), keys: [] };
			unit.elements.add(element);
			unit.keys.push(key);
			units.set(root, unit);
		};
		for (const key of all) add(key);
		return [...units.values()].map(({ elements, keys }) => ({
			elements: [...elements].sort(byWeight(versions)),
			keys: keys.sort(),
		}));
	}
}

/**
 * Puts what a unit is about first: pages before groups before their members before connectors
 * before parts of a shape; else in the order of their names.
 */
function byWeight([, mine, theirs]: Versions): (a: string, b: string) => number {
	const entry = (node: string, path: string) =>
		theirs.entries.get(keyOf(node, path)) ?? mine.entries.get(keyOf(node, path));
	const weigh = (element: string): number => {
		if (element.includes('|')) return 1000;
		if (isScope(element)) return isMaster(element) ? 1 : 0;
		if (!isShapeNode(element)) return 2;
		let depth = entry(element, 'c/BeginX') === undefined ? 0 : 100;
		for (let at = refIn(entry(element, '#parent')); at && depth < 200; depth++)
			at = refIn(entry(at, '#parent'));
		return 2 + depth;
	};
	return (a, b) => weigh(a) - weigh(b) || (a < b ? -1 : a > b ? 1 : 0);
}

function withoutUnits(auto: Entries, units: readonly MergeUnit[]): Entries {
	for (const { keys } of units) for (const key of keys) auto.delete(key);
	return auto;
}

/** Changes that do not meet in one entry and still contradict each other. */
function* extraConflicts(
	all: ReadonlySet<string>,
	[base, mine, theirs]: Versions,
	changedIn: (index: 0 | 1, key: string) => boolean,
): Generator<string> {
	const moved = new Map<string, Set<0 | 1>>();
	const macros: [boolean, boolean] = [false, false];
	const connections = [0, 1].every((index) =>
		[...all].some(
			(key) => /^package\|.*\/connections#/.test(key) && changedIn(index as 0 | 1, key),
		),
	);
	const glue = new Map<string, string[]>();
	for (const key of all) {
		const [node, path] = [nodeOf(key), pathOf(key)];
		const [l, r] = [mine.entries.get(key), theirs.entries.get(key)];
		if (node === 'macros')
			for (const index of [0, 1] as const) {
				if (changedIn(index, key)) macros[index] = true;
				// Taking a project or ribbon away is never a side effect of a merge.
				const now = index === 0 ? l : r;
				if (base.entries.has(key) && now === undefined && (l ?? r) !== undefined) yield key;
			}
		if (connections && node.startsWith('data:') && path === 'set' && !sameValue(l, r)) yield key;
		if (!isShapeNode(node)) continue;
		// A place counts from the group a shape is in.
		if (FRAME.test(path))
			for (const index of [0, 1] as const)
				if (changedIn(index, key)) moved.set(node, (moved.get(node) ?? new Set()).add(index));
		if (path.startsWith('glue/')) glue.set(node, [...(glue.get(node) ?? []), key]);
	}
	if (macros[0] && macros[1])
		for (const key of all)
			if (nodeOf(key) === 'macros' && !sameValue(mine.entries.get(key), theirs.entries.get(key)))
				yield key;
	for (const [node, by] of moved) {
		const key = keyOf(node, '#parent');
		const [l, r] = [mine.entries.get(key), theirs.entries.get(key)];
		const isThere = [mine, theirs].every(({ entries }) => entries.has(presenceOf(node)));
		if (
			l !== r &&
			isThere &&
			((changedIn(0, key) && by.has(1)) || (changedIn(1, key) && by.has(0)))
		)
			yield key;
	}
	// One end of a connector is glued to one shape.
	for (const keys of glue.values()) {
		const ends = new Map<string, string>();
		for (const key of keys) {
			const added = [0, 1].filter(
				(index) => changedIn(index as 0 | 1, key) && [mine, theirs][index]!.entries.has(key),
			);
			if (!added.length) continue;
			const { fc } = JSON.parse(String(mine.entries.get(key) ?? theirs.entries.get(key))) as {
				fc: string;
			};
			const other = ends.get(fc);
			if (other !== undefined) {
				yield key;
				yield other;
			}
			ends.set(fc, key);
		}
	}
}

/** Pages with a shape that would be in itself: each version put one of two groups in the other. */
function cycles(auto: Entries, units: readonly MergeUnit[], chosen: Entries): string[] {
	const parents = new Map<string, string>();
	const note = (key: string, value: Value | undefined): void => {
		const parent = key.endsWith('|#parent') ? refIn(value) : undefined;
		if (parent !== undefined) parents.set(nodeOf(key), parent);
	};
	for (const [key, value] of auto) note(key, value);
	for (const { keys } of units)
		for (const key of keys) {
			if (key.endsWith('|#parent')) parents.delete(nodeOf(key));
			note(key, chosen.get(key));
		}
	const scopes = new Set<string>();
	const fine = new Set<string>();
	for (const node of parents.keys()) {
		const path = new Set<string>();
		let at: string | undefined = node;
		while (at !== undefined && !fine.has(at)) {
			if (path.has(at)) {
				scopes.add(scopeOf(node));
				break;
			}
			path.add(at);
			at = parents.get(at);
		}
		for (const seen of path) fine.add(seen);
	}
	return [...scopes];
}
