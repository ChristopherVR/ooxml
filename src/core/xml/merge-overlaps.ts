// Names the overlaps of a three-way XML merge that a choice between the versions can settle: ones
// inside an item whose identity is certain, which is then taken whole from one version, so that no
// match has to be guessed. Not part of `ooxml-core/xml`: the mergers of documents load it.
import {
	MAX_OVERLAPS,
	chosenSide,
	describeOverlap,
	type MergeChoices,
	type MergeOverlap,
	type MergeOverlapStep,
	type MergeSide,
} from '../text/merge-overlap';
import {
	OPAQUE,
	STATE,
	isAlike,
	isTail,
	placeOf,
	placeOfRuns,
	read,
	readAll,
	type OverlapRules,
} from './merge-overlap-content';
import { moveFinder, splitRegions, type Region } from './merge-regions';
import { sameList, tag } from './merge-sequence';
import { textMoves } from './merge-text-moves';
import type { ElementVersions, OverlapNamer, XmlMergeOptions } from './merge-three-way';
import { NS } from './namespaces';
import { buildXml, elements } from './xml';

/** The most overlaps named in one part before the whole part is one; more are shown in groups. */
const MAX_NAMED = 4 * MAX_OVERLAPS;

/** `nameOverlaps` of {@link XmlMergeOptions} for one part; with `isWhole`, it is one overlap. */
export function overlapNamer(
	part: string,
	rules: OverlapRules,
	choices?: MergeChoices,
	isWhole = false,
): NonNullable<XmlMergeOptions['nameOverlaps']> {
	return (roots, options, issues): OverlapNamer => {
		const list: MergeOverlap[] = [];
		const textOf = (element: Element) => read(element, rules).text;
		const namesOf = (element: Element) => {
			const state = element.getAttribute(STATE);
			const names = options.uniqueNames?.(element) ?? [];
			return state?.startsWith(OPAQUE) ? [...names, state] : names;
		};
		const moves = textMoves(roots, textOf, namesOf);
		const hidden = new Set<Element>();
		const parentOf = (element: Element) =>
			element.parentNode?.nodeType === 1 ? (element.parentNode as Element) : undefined;
		const isItem = (element: Element) => {
			const parent = parentOf(element);
			return Boolean(parent && options.allowResize?.(parent, element));
		};
		const keyOf = (element: Element) => {
			const parent = parentOf(element);
			return parent && options.keyElement?.(element, parent);
		};
		const finder = moveFinder(roots, {
			isParagraph: rules.isParagraph,
			text: textOf,
			names: namesOf,
			key: keyOf,
		});
		// The two versions of alternate content say the same: a choice for one of them splits them.
		const isAlternate = (element: Element) => {
			for (let up = parentOf(element); up; up = parentOf(up))
				if (up.namespaceURI === NS.mc) return true;
			return false;
		};
		const isUnit = (element: Element) => !isAlternate(element) && rules.unit(element);
		/** The issues that a choice can settle. */
		const named = new Set<string>();
		const isSettled = (from: number) => issues.slice(from).every((issue) => named.has(issue));
		/** Forgets the issues and overlaps from an attempt; the result brings them back. */
		const undo = (before: number, known: number) => {
			const [own, shown] = [issues.splice(before), list.splice(known)];
			const names = own.filter((issue) => named.delete(issue));
			return () => {
				issues.push(...own);
				list.push(...shown);
				for (const issue of names) named.add(issue);
			};
		};
		const add = (
			versions: readonly (readonly Element[] | undefined)[],
			path: string,
			known: number,
			place: MergeOverlapStep[],
		): MergeSide | 'open' => {
			const overlap = describeOverlap({
				part,
				path,
				place,
				content: readAll(versions, rules),
				source: versions.map((version) => version?.map(buildXml)),
			});
			list.splice(known, list.length, overlap);
			return chosenSide(choices, overlap.id) ?? 'open';
		};
		const sampleOf = (versions: ElementVersions) => (versions[1] ?? versions[0] ?? versions[2])!;
		const one = (versions: ElementVersions) => versions.map((element) => element && [element]);
		/**
		 * Names the overlap at an element in place of all named after the first `known`. Returns the
		 * chosen version, `open` without a choice, and undefined where the element cannot be chosen.
		 */
		const name = (versions: ElementVersions, path: string, known: number) => {
			const [base, local, remote] = versions;
			const sample = (base ?? local ?? remote)!;
			const parent = parentOf(sample);
			if (!isUnit(sample) || known >= MAX_NAMED) return undefined;
			// Without an identity, two new items are not two versions of one.
			if (
				!base &&
				keyOf(sample) === undefined &&
				(isItem(sample) || (parent && rules.isList(parent) && !rules.isFixed(sample)))
			)
				return undefined;
			if (base && !rules.hasSeparateValues) {
				if (local && remote) {
					if (moves.isShared(base, [local, remote])) return undefined;
				} else if (moves.isElsewhere(base, local ? 2 : 1, isItem(base))) return undefined;
			}
			return add(one(versions), path, known, rules.place(sampleOf(versions)));
		};
		const copy = (element: Element) => roots[2]!.ownerDocument.importNode(element, true) as Element;
		type Merge = Parameters<OverlapNamer['settle']>[2];
		/**
		 * Merges a list by regions between certain items: a region that one version changed is taken
		 * from it, one that both changed is an overlap, with all regions something moved between.
		 */
		const mergeRegions = (versions: ElementVersions, path: string, merge: Merge) => {
			const parents = versions as readonly [Element, Element, Element];
			if (isAlternate(parents[0]) || rules.canSplit?.(parents) === false) return undefined;
			const rows = parents.map((parent) =>
				elements(parent).filter((child) => !rules.isFixed(child)),
			) as [Element[], Element[], Element[]];
			const [before, known] = [issues.length, list.length];
			for (const item of rows.flat()) hidden.add(item);
			const out = merge(versions, path);
			for (const item of rows.flat()) hidden.delete(item);
			if (!out || !isSettled(before)) return undefined;
			const regions = splitRegions(rows, (item) => keyOf(item));
			const groups = finder.connect(regions);
			const taken = new Map<number, readonly Element[]>();
			/** One choice for all of `group`; false where something of it may be outside of the list. */
			const ask = (group: readonly number[]): boolean => {
				const own = group.map((at) => regions[at]!);
				if (list.length >= MAX_NAMED || finder.isOutside(own, parents)) return false;
				const slices = [0, 1, 2].map((version) => own.map(({ slices }) => slices[version]!));
				const runs = [slices[1]!, slices[0]!, slices[2]!].map((all) =>
					all.filter((run) => run.length),
				);
				const side = add(
					slices.map((all) => (all.some((run) => run.length) ? all.flat() : undefined)),
					`${path}/${own.map(({ at, slices: [was] }) => `${at[0]}+${was.length}`).join()}`,
					list.length,
					placeOfRuns(
						runs.find((run) => run.length)!,
						rules,
					),
				);
				if (side === 'open') {
					const issue = `${path}: overlapping changes of a list`;
					issues.push(issue);
					named.add(issue);
				}
				for (const at of group) taken.set(at, regions[at]!.slices[side === 'theirs' ? 2 : 1]);
				return true;
			};
			for (const group of groups) {
				const own = group.map((at) => regions[at]!);
				const by = [0, 1].map((version) => own.some(({ changed }) => changed[version]));
				if (!by[0] || !by[1] || own.every(({ isSame }) => isSame)) {
					for (const at of group) taken.set(at, regions[at]!.slices[by[0] ? 1 : 2]);
					continue;
				}
				const [first] = own;
				const items = first!.slices.map(([item]) => item) as unknown as ElementVersions;
				if (own.length === 1 && isOneItem(first!, items)) {
					const [asked, listed] = [issues.length, list.length];
					const node = settle(items, `${path}/${first!.at[0]}`, merge);
					if (isSettled(asked)) {
						taken.set(group[0]!, node ? [node] : []);
						continue;
					}
					undo(asked, listed);
				}
				if (!ask(group)) return undefined;
			}
			// What stopped the merge is somewhere in the changes, although none of them overlap.
			if (list.length === known && groups.length && !ask(groups.flat().sort((a, b) => a - b)))
				return undefined;
			const end = elements(out).find((child) => !rules.isFixed(child) || isTail(child));
			regions.forEach(({ slices }, at) => {
				for (const item of taken.get(at) ?? slices[1])
					out.insertBefore(item.parentNode ? copy(item) : item, end ?? null);
			});
			return out;
		};
		/** Whether a region is one item in each version that is certain, or likely, to be the same. */
		const isOneItem = ({ slices }: Region, items: ElementVersions) => {
			if (slices.some((slice) => slice.length !== 1)) return false;
			const [base, local, remote] = items as readonly [Element, Element, Element];
			if (tag(base) !== tag(local) || tag(base) !== tag(remote)) return false;
			const key = keyOf(base);
			return key === undefined
				? [local, remote].every((item) => isAlike(textOf(base), textOf(item)))
				: key === keyOf(local) && key === keyOf(remote);
		};
		const settle: OverlapNamer['settle'] = (versions, path, merge) => {
			const [before, known] = [issues.length, list.length];
			const isRoot = path === 'root';
			const take = (side: MergeSide | 'open') => {
				if (side === 'open') for (const issue of issues.slice(before)) named.add(issue);
				else undo(before, list.length);
				const [, mine, theirs] = versions;
				const taken = side === 'mine' ? mine : side === 'theirs' ? theirs : (mine ?? theirs);
				return taken && copy(taken);
			};
			const whole = () => {
				issues.push(`${path}: overlapping changes of the part`);
				return take(add(one(versions), path, known, rules.whole()));
			};
			if (isRoot && isWhole) return whole();
			const out = merge(versions, path);
			if (isSettled(before)) return out;
			if (versions.every((element) => element && rules.isList(element))) {
				const restore = undo(before, known);
				const merged = mergeRegions(versions, path, merge);
				if (merged && isSettled(before)) return merged;
				undo(before, known);
				restore();
			}
			if (isRoot) return whole();
			const side = name(versions, path, known);
			return side ? take(side) : out;
		};
		/** Names what both versions added at one place of a list, and tells which items to leave out. */
		const additions = (
			local: ReadonlyMap<string, Element>,
			remote: ReadonlyMap<string, Element>,
			isKeyed: (key: string) => boolean,
			path: string,
		) => {
			const [mine, theirs] = [[...local.keys()], [...remote.keys()]];
			const shared = mine.filter((key) => remote.has(key));
			if (
				!sameList(
					shared,
					theirs.filter((key) => local.has(key)),
				)
			)
				return undefined;
			const left = new Set<string>();
			let isOpen = false;
			const between = (keys: readonly string[], at: number) =>
				keys.slice(
					at ? keys.indexOf(shared[at - 1]!) + 1 : 0,
					at < shared.length ? keys.indexOf(shared[at]!) : keys.length,
				);
			for (let at = 0; at <= shared.length; at++) {
				const [own, other] = [between(mine, at), between(theirs, at)];
				if (!own.length || !other.length) continue;
				const items = [own.map((key) => local.get(key)!), other.map((key) => remote.get(key)!)];
				if ([...own, ...other].every(isKeyed)) continue;
				if (list.length >= MAX_NAMED) return undefined;
				if (
					items.some((row, branch) =>
						row.some(
							(item) => !isUnit(item) || !isItem(item) || moves.isFromBase(item, branch + 1),
						),
					)
				)
					return undefined;
				const side = add(
					[undefined, ...items],
					`${path}/after ${shared[at - 1] ?? ''}`,
					list.length,
					placeOf(items[0]!, rules),
				);
				if (side === 'open') isOpen = true;
				for (const key of side === 'theirs' ? own : other) left.add(key);
			}
			return left.size ? { left, isOpen } : undefined;
		};
		return {
			hidden,
			report: () => (list.length && isSettled(0) ? { overlaps: list } : {}),
			settle,
			order(local, remote, isKeyed, path, orderOf) {
				const added = additions(local, remote, isKeyed, path);
				if (!added) return undefined;
				const without = (map: ReadonlyMap<string, Element>) =>
					[...map.keys()].filter((key) => !added.left.has(key));
				const order = orderOf(without(local), without(remote));
				if (order && added.isOpen) {
					const issue = `${path}: incompatible element order`;
					issues.push(issue);
					named.add(issue);
				}
				return order;
			},
		};
	};
}
