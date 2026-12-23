// Names the overlaps of a three-way XML merge that a choice between the versions can settle: ones
// inside an item whose identity is certain, which is then taken whole from one version, so that no
// match has to be guessed. Not part of `ooxml-core/xml`: the mergers of documents load it.
import {
	chosenSide,
	describeOverlap,
	type MergeChoices,
	type MergeOverlap,
	type MergeOverlapStep,
	type MergeSide,
} from '../text/merge-overlap';
import { wordsOf } from '../text/words';
import { MOVED, sameList, tag } from './merge-sequence';
import type { OverlapNamer, XmlMergeOptions } from './merge-three-way';
import { NS } from './namespaces';
import { buildXml, elements } from './xml';

export interface OverlapRules {
	/**
	 * `whole` for an item that can be taken whole from either version, `presence` for one that can
	 * only be kept or left out: what differs inside it is not offered at its level.
	 */
	unit: (element: Element) => 'whole' | 'presence' | undefined;
	/** Where an element is. */
	place: (element: Element) => MergeOverlapStep[];
	/** The characters of an element without children; undefined when it is formatting. */
	text: (element: Element) => string | undefined;
	/** Whether an element is a picture or another object, shown as one character. */
	isObject: (element: Element) => boolean;
}

/** Attributes that say which editing session wrote something, not what a reader sees. */
const BOOKKEEPING = /^(?:rsid|paraId$|textId$)/u;

/** The text of an element, and its other markup as readable entries. */
function read(root: Element, rules: OverlapRules) {
	const properties: string[] = [];
	const bookkeeping: string[] = [];
	const visit = (node: Element, parent: string): string => {
		const name = node.localName ?? node.tagName;
		const children = elements(node);
		const own = children.length ? undefined : rules.text(node);
		if (own !== undefined) return own;
		const attributes = Array.from(node.attributes).filter(
			({ name: full }) => full !== 'xmlns' && !full.startsWith('xmlns:') && full !== 'xml:space',
		);
		// A field code or deleted text, for example: not what the reader sees, but part of the item.
		const hidden = children.length ? '' : (node.textContent ?? '');
		const shown = attributes.filter((entry) => !BOOKKEEPING.test(entry.localName ?? entry.name));
		const label = parent ? `${parent}/${name}` : name;
		const only = shown.length === 1 && shown[0]!.localName === 'val' ? shown[0]!.value : undefined;
		if (shown.length || !children.length) {
			const values = shown.map((entry) => `${entry.localName}=${entry.value}`);
			const facts = only === undefined ? [label, ...values].join(' ') : `${label}: ${only}`;
			properties.push(hidden ? `${facts}: ${hidden}` : facts);
		}
		for (const entry of attributes)
			if (!shown.includes(entry)) bookkeeping.push(`${label} ${entry.localName}=${entry.value}`);
		const text = children.map((child) => visit(child, name)).join('');
		return `${rules.isObject(node) ? '\uFFFC' : ''}${text}${name === 'p' && node !== root ? '\n' : ''}`;
	};
	return { text: visit(root, '').replace(/\n+$/u, ''), properties, bookkeeping };
}

function readAll(versions: readonly (readonly Element[] | undefined)[], rules: OverlapRules) {
	const parts = versions.map((version) => version?.map((element) => read(element, rules)));
	const content = (all: boolean) =>
		parts.map(
			(part) =>
				part && {
					text: part.map(({ text }) => text).join('\n'),
					properties: part.flatMap(({ properties, bookkeeping }) =>
						all ? [...properties, ...bookkeeping] : properties,
					),
				},
		);
	const seen = content(false);
	const present = seen.filter((part) => part !== undefined);
	// Versions that look the same differ in something: show at least that.
	return new Set(present.map((part) => JSON.stringify(part))).size > 1 ? seen : content(true);
}

/** The texts of the items of one kind in a version, and how often it has each. */
function itemTexts(root: Element, name: string, rules: OverlapRules): Map<string, number> {
	const found = new Map<string, number>();
	for (const node of Array.from(root.getElementsByTagName('*')))
		if (tag(node) === name) {
			const text = read(node, rules).text.trim();
			if (text) found.set(text, (found.get(text) ?? 0) + 1);
		}
	return found;
}

/** Whether two texts share at least half of the words of either: one may be the other, edited. */
function resembles(a: string, b: string): boolean {
	const [left, right] = [wordsOf(a.toLowerCase()), wordsOf(b.toLowerCase())];
	const rest = new Set(right);
	const shared = new Set(left.filter((word) => rest.has(word))).size;
	return shared * 2 >= Math.min(new Set(left).size, rest.size) && shared > 0;
}

/** `nameOverlaps` of {@link XmlMergeOptions} for one part. */
export function overlapNamer(
	part: string,
	rules: OverlapRules,
	choices?: MergeChoices,
): NonNullable<XmlMergeOptions['nameOverlaps']> {
	return (roots, options, issues): OverlapNamer => {
		const list: MergeOverlap[] = [];
		const texts = new Map<string, Map<string, number>>();
		const textsOf = (version: number, name: string) => {
			const key = `${version} ${name}`;
			const known = texts.get(key) ?? itemTexts(roots[version]!, name, rules);
			texts.set(key, known);
			return known;
		};
		const isItem = (element: Element) =>
			element.parentNode?.nodeType === 1 &&
			options.allowResize?.(element.parentNode as Element, element) === true;
		/**
		 * Whether `item`, which `version` left out (or added), may be elsewhere in that version (or
		 * come from the base): taking the other version there would double or lose it.
		 */
		const mayHaveMoved = (item: Element, version: number, added: boolean): boolean => {
			const text = read(item, rules).text.trim();
			if (!wordsOf(text).length) return true;
			const [own, before] = [textsOf(version, tag(item)), textsOf(0, tag(item))];
			if (added) {
				if (before.has(text)) return true;
				return [...before].some(
					([other, count]) => (own.get(other) ?? 0) < count && resembles(text, other),
				);
			}
			if ((own.get(text) ?? 0) >= (before.get(text) ?? 0)) return true;
			return [...own].some(([other]) => !before.has(other) && resembles(text, other));
		};
		// The two versions of alternate content say the same: a choice for one of them splits them.
		const unitOf = (element: Element) => {
			for (let up = element.parentNode; up?.nodeType === 1; up = up.parentNode)
				if ((up as Element).namespaceURI === NS.mc) return undefined;
			return rules.unit(element);
		};
		const add = (
			versions: readonly (readonly Element[] | undefined)[],
			path: string,
			known: number,
		): MergeSide | 'open' => {
			const sample = (versions[1] ?? versions[0] ?? versions[2])![0]!;
			const overlap = describeOverlap({
				part,
				path,
				place: rules.place(sample),
				content: readAll(versions, rules),
				source: versions.map((version) => version?.map(buildXml)),
			});
			list.splice(known, list.length, overlap);
			return chosenSide(choices, overlap.id) ?? 'open';
		};
		/**
		 * Names the overlap at an element in place of all named after the first `known`. Returns the
		 * chosen version, `open` without a choice, and undefined where the element cannot be chosen.
		 */
		const name = (
			[base, local, remote]: Parameters<OverlapNamer['settle']>[0],
			path: string,
			known: number,
		) => {
			const sample = (base ?? local ?? remote)!;
			const unit = unitOf(sample);
			const isKeyed =
				sample.parentNode?.nodeType === 1 &&
				options.keyElement?.(sample, sample.parentNode as Element) !== undefined;
			if (!unit || (unit === 'presence' && base && local && remote)) return undefined;
			if (!base && !isKeyed && (unit === 'presence' || isItem(sample))) return undefined;
			if (base && !(local && remote) && isItem(base) && mayHaveMoved(base, local ? 2 : 1, false))
				return undefined;
			return add(
				[base, local, remote].map((element) => element && [element]),
				path,
				known,
			);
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
				if (
					items.some((row, branch) =>
						row.some(
							(item) => !unitOf(item) || !isItem(item) || mayHaveMoved(item, branch + 1, true),
						),
					)
				)
					return undefined;
				const side = add(
					[undefined, ...items],
					`${path}/after ${shared[at - 1] ?? ''}`,
					list.length,
				);
				if (side === 'open') isOpen = true;
				for (const key of side === 'theirs' ? own : other) left.add(key);
			}
			return left.size ? { left, isOpen } : undefined;
		};
		/** The issues that a choice can settle. */
		const named = new Set<string>();
		return {
			report: () =>
				!list.length
					? {}
					: !issues.length
						? { isChosen: true }
						: issues.every((issue) => named.has(issue))
							? { overlaps: list }
							: {},
			settle(versions, path, merge) {
				const [before, known] = [issues.length, list.length];
				const out = merge();
				const own = issues.slice(before);
				if (own.every((issue) => named.has(issue)) || own.some((issue) => issue.endsWith(MOVED)))
					return out;
				const side = name(versions, path, known);
				if (!side) return out;
				if (side === 'open') for (const issue of own) named.add(issue);
				else issues.length = before;
				const [, mine, theirs] = versions;
				const taken = side === 'mine' ? mine : side === 'theirs' ? theirs : (mine ?? theirs);
				return taken && (roots[2]!.ownerDocument.importNode(taken, true) as Element);
			},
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
