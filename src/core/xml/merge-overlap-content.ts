// What a merge shows of an overlap in XML: where it is, and the text and other markup that each
// version has there.
import type { MergeOverlapStep } from '../text/merge-overlap';
import { wordsOf } from '../text/words';
import { elements } from './xml';

export interface OverlapRules {
	/** The elements are separate values, such as a title: equal words in two of them are no move. */
	hasSeparateValues?: boolean;
	/** Whether an element can be taken whole from either version. */
	unit: (element: Element) => boolean;
	/** Whether runs of an element's children can be taken from either version. */
	isList: (element: Element) => boolean;
	/** Whether a child of a list is not an item of it, such as the properties of a table. */
	isFixed: (child: Element) => boolean;
	/** Whether items of a list can come from different versions, as far as the list itself tells. */
	canSplit?: (versions: readonly Element[]) => boolean;
	isParagraph: (element: Element) => boolean;
	/** Where an element is. */
	place: (element: Element) => MergeOverlapStep[];
	/** Where a run of items is, when it is not from the place of the first to that of the last. */
	placeRun?: (items: readonly Element[]) => MergeOverlapStep[] | undefined;
	/** Where the whole part is. */
	whole: () => MergeOverlapStep[];
	/** The characters of an element without children; undefined when it is formatting. */
	text: (element: Element) => string | undefined;
	/** Whether an element is a picture or another object, shown as one character. */
	isObject: (element: Element) => boolean;
	/** What to show for an attribute, such as the content of the part it names. */
	describe?: (attribute: Attr) => string | undefined;
}

/** Set on an element that names other content: a digest of what that is in this version. */
export const STATE = 'merge-state';
/** Starts the state of content that is only taken whole, so that it can be found where it moved. */
export const OPAQUE = 'o:';
/** Starts the state of content that is merged by itself: two changes of it are no conflict here. */
export const MERGED = 'm:';
/** `resolveAttribute` of a merge whose elements carry the state of what they name. */
export const mergeState = (
	name: string,
	values: readonly (string | undefined)[],
): string | undefined =>
	name === STATE && values.every((value) => value === undefined || value.startsWith(MERGED))
		? MERGED
		: undefined;

/** Attributes that say which editing session wrote something, not what a reader sees. */
const BOOKKEEPING = /^(?:rsid|paraId$|textId$)/u;

/** The text of an element, and its other markup as readable entries. */
export function read(root: Element, rules: OverlapRules) {
	const properties: string[] = [];
	const bookkeeping: string[] = [];
	const visit = (node: Element, parent: string): string => {
		const name = node.localName ?? node.tagName;
		const children = elements(node);
		const own = children.length ? undefined : rules.text(node);
		if (own !== undefined) return own;
		const attributes = Array.from(node.attributes).filter(
			({ name: full }) =>
				full !== STATE && full !== 'xmlns' && !full.startsWith('xmlns:') && full !== 'xml:space',
		);
		// A field code or deleted text, for example: not what the reader sees, but part of the item.
		const hidden = children.length ? '' : (node.textContent ?? '');
		const shown = attributes.filter((entry) => !BOOKKEEPING.test(entry.localName ?? entry.name));
		const label = parent ? `${parent}/${name}` : name;
		const only =
			shown.length === 1 && shown[0]!.localName === 'val'
				? (rules.describe?.(shown[0]!) ?? shown[0]!.value)
				: undefined;
		if (shown.length || !children.length) {
			const values = shown.map(
				(entry) => `${entry.localName}=${rules.describe?.(entry) ?? entry.value}`,
			);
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

/** What each version has at an overlap. */
export function readAll(
	versions: readonly (readonly Element[] | undefined)[],
	rules: OverlapRules,
) {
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

/** Whether a fixed child of a list comes after its items. */
export const isTail = (child: Element) =>
	child.localName === 'sectPr' || child.localName === 'extLst';
/** Whether two texts have at least half of the words of either in common, or neither has any. */
export function isAlike(a: string, b: string): boolean {
	const [left, right] = [a, b].map((text) => new Set(wordsOf(text.toLowerCase())));
	const same = [...left!].filter((word) => right!.has(word)).length;
	return same * 2 >= Math.min(left!.size, right!.size);
}

/** The place of a run of items: from the first to the last. */
export function placeOf(items: readonly Element[], rules: OverlapRules): MergeOverlapStep[] {
	const own = rules.placeRun?.(items);
	if (own) return own;
	const first = rules.place(items[0]!);
	const [from, to] = [first.at(-1), rules.place(items.at(-1)!).at(-1)];
	return from?.number !== undefined && to?.number !== undefined && to.number > from.number
		? [...first.slice(0, -1), { ...from, to: to.number }]
		: first;
}

/** One place for several runs: each of them, or all from the first to the last. */
export function placeOfRuns(
	runs: readonly (readonly Element[])[],
	rules: OverlapRules,
): MergeOverlapStep[] {
	if (runs.length > MAX_RUNS) return placeOf([runs[0]![0]!, runs.at(-1)!.at(-1)!], rules);
	const [first, ...rest] = runs.map((run) => placeOf(run, rules));
	return rest.reduce((steps, place) => {
		let same = 0;
		while (same < place.length && isSameStep(place[same]!, first![same])) same++;
		return [...steps, ...place.slice(same)];
	}, first!);
}
const isSameStep = (a: MergeOverlapStep, b: MergeOverlapStep | undefined) =>
	JSON.stringify(a) === JSON.stringify(b);
/** The most separate runs one place names. */
const MAX_RUNS = 3;
