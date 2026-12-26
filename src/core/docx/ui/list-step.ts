// Notes, comment threads, headers, footers and page setup are whole lists in one document attribute.
// In a step session a step sets the whole list, for others too, but undoing it takes back only the entries it
// changed: what co-authors did to the others meanwhile stays.
import type { Node } from 'prosemirror-model';
import {
	DocAttrStep,
	StepMap,
	type Step,
	type StepResult,
	type Transform,
} from 'prosemirror-transform';
import type { Block, Note } from '../model';
import { parseJsonList } from './note-data';
import { sectionLayoutLists, sectionPartLists } from './section-part-data';

export type Entry = { id: string; parentId?: unknown };
export type Lists = Record<string, Entry[]>;
/** How an attribute's text is taken apart into lists by name, and put together again. */
export interface ListCodec {
	read(text: unknown): Lists | undefined;
	write(lists: Lists): string;
}

export const LIST_ATTRIBUTES = ['noteParts', 'commentThreads', 'sectionParts', 'sections'] as const;
type ListAttribute = (typeof LIST_ATTRIBUTES)[number];
const isListAttribute = (attr: string): attr is ListAttribute =>
	LIST_ATTRIBUTES.some((name) => name === attr);

/** How the entries of each are named: a peer can say that its step is about anything. */
const KEYS: Record<ListAttribute, RegExp> = {
	noteParts: /^(foot|end)notes:/,
	commentThreads: /^:/,
	sectionParts: /^(ends|headers|footers|content):/,
	sections: /^\w+:/,
};
/** Those of `keys` that name an entry of the list. */
export const entryKeys = (attr: ListAttribute, keys: Iterable<unknown>): string[] =>
	[...keys].filter((key): key is string => typeof key === 'string' && KEYS[attr].test(key));

/** The name of the list an entry's key is of. */
export const listNameOf = (key: string): string => key.slice(0, key.indexOf(':'));

export const isEntry = (value: unknown): value is Entry =>
	typeof (value as Entry | null)?.id === 'string';

/** Lists by name: one that a peer names `constructor` is a list like any other. */
export const noLists = (): Lists => Object.create(null) as Lists;

const LISTS: ListCodec = {
	/** The lists a text holds by name (a bare list has none), without whatever is no entry. */
	read(text) {
		const value = parseJsonList(text);
		if (!value || typeof value !== 'object') return undefined;
		const lists = noLists();
		for (const [name, list] of Object.entries(Array.isArray(value) ? { '': value } : value))
			if (Array.isArray(list)) lists[name] = list.filter(isEntry);
		return lists;
	},
	write: (lists) => JSON.stringify(lists[''] ?? lists),
};
export const codecOf = (attr: string): ListCodec =>
	attr === 'sectionParts' ? sectionPartLists : attr === 'sections' ? sectionLayoutLists : LISTS;

/**
 * `entries` with the comments that ones among them answer, taken from `all` where they are gone:
 * an answer without its comment would be shown nowhere.
 */
export function withParents(entries: Entry[], all: readonly Entry[]): Entry[] {
	if (!entries.some(({ parentId }) => typeof parentId === 'string')) return entries;
	const held = new Set(entries.map(({ id }) => id));
	const known = new Map([...all].reverse().map((entry) => [entry.id, entry]));
	return entries.flatMap((entry) => {
		const parent = known.get(entry.parentId as string);
		if (!parent || held.has(parent.id)) return [entry];
		held.add(parent.id);
		return [parent, entry];
	});
}

/** The entries by the name of their list and their id. */
export const entriesByKey = (lists: Lists): Map<string, Entry> =>
	new Map(
		Object.entries(lists).flatMap(([name, list]) =>
			list.map((entry) => [`${name}:${entry.id}`, entry] as const),
		),
	);
const textsOf = (lists: Lists): Map<string, string> =>
	new Map([...entriesByKey(lists)].map(([key, entry]) => [key, JSON.stringify(entry)]));

/** What two authors made of the text `base`, or undefined where one of the three is no text. */
type StoryMerge = (
	base: unknown,
	mine: unknown,
	theirs: unknown,
	undoes?: boolean,
) => Block[] | undefined;
let mergeStories: StoryMerge | undefined;
/** Gives what puts two versions of one text together (`ooxml-core/docx/shared-content`). */
export const provideStoryMerge = (merge: StoryMerge | undefined): void => {
	mergeStories = merge;
};

export const blocksOf = (entry: Entry | undefined): unknown =>
	(entry as Partial<Note> | undefined)?.blocks;

/**
 * `entry`, a note, header or footer, with the change from the text `from` to that of `to` made in
 * it. Undefined where that cannot be, and one of the two has to stay. `undoes`: the change takes an
 * earlier one back.
 */
export function withText(
	entry: Entry | undefined,
	from: unknown,
	to: Entry | undefined,
	undoes = false,
): Entry | undefined {
	const blocks = mergeStories?.(from, blocksOf(to), blocksOf(entry), undoes);
	return blocks && ({ ...entry, blocks } as Entry);
}

/** The part that a section's header or footer names. */
const partNameOf = (slot: Entry): unknown =>
	(slot as Entry & { part?: { partName?: unknown } }).part?.partName;

/**
 * Adds to `lists` the texts that its headers and footers name and it lacks, from the first of
 * `sources` that has them: one person can take a header from its last section while another gives
 * it to a section.
 */
function addNamedTexts(lists: Lists, sources: readonly Lists[]): void {
	const held = new Set(lists.content?.map(({ id }) => id));
	const named = new Set([...(lists.headers ?? []), ...(lists.footers ?? [])].map(partNameOf));
	for (const { content = [] } of sources)
		for (const text of content)
			if (named.has(text.id) && !held.has(text.id)) {
				held.add(text.id);
				(lists.content ??= []).push(text);
			}
}

/**
 * The headers and footers of `lists` whose text is among the `changed` entries. Writing in a header
 * is about the sections that show it too: a header that somebody else removes meanwhile stays, with
 * the text written in it.
 */
function slotsShowing(lists: Lists, changed: ReadonlySet<string>): string[] {
	return ['headers', 'footers'].flatMap((name) =>
		(lists[name] ?? [])
			.filter((slot) => changed.has(`content:${partNameOf(slot)}`))
			.map(({ id }) => `${name}:${id}`),
	);
}

/** The entries that differ between two texts, and those the change is about with them. */
export function changedEntries(attr: string, from: unknown, to: unknown): ReadonlySet<string> {
	const { read } = codecOf(attr);
	const [lists, target] = [read(from) ?? {}, read(to) ?? {}];
	const [before, after] = [textsOf(lists), textsOf(target)];
	const changed = new Set(
		[...before.keys(), ...after.keys()].filter((key) => before.get(key) !== after.get(key)),
	);
	for (const key of slotsShowing(target, changed)) changed.add(key);
	return changed;
}

/**
 * `current` with the change from `base` to `value` made to the entries of `own`. One that somebody
 * changed or deleted since `base` stays as it is, unless the change takes it out; the change is made
 * in a text that somebody wrote in.
 */
function changeEntries(
	{ read, write }: ListCodec,
	base: unknown,
	current: unknown,
	value: unknown,
	own: ReadonlySet<string>,
): unknown {
	const [lists, target] = [read(current) ?? noLists(), read(value) ?? noLists()];
	if ('' in lists !== '' in target) return value;
	const from = read(base) ?? {};
	const [before, now, earlier] = [textsOf(from), textsOf(lists), entriesByKey(from)];
	const changed = noLists();
	for (const name of new Set([...Object.keys(lists), ...Object.keys(target)])) {
		const wanted = new Map((target[name] ?? []).map((entry) => [entry.id, entry]));
		const added = [...wanted.values()].filter(({ id }) => {
			const key = `${name}:${id}`;
			return own.has(key) && !before.has(key) && !now.has(key);
		});
		const kept = (lists[name] ?? []).flatMap((entry) => {
			const key = `${name}:${entry.id}`;
			if (!own.has(key) || !before.has(key)) return [entry];
			const next = wanted.get(entry.id);
			if (!next) return [];
			if (now.get(key) === before.get(key)) return [next];
			// Only an undo is put on a list that is not the one it was made for.
			return [withText(entry, blocksOf(earlier.get(key)), next, true) ?? entry];
		});
		if (lists[name] || added.length)
			changed[name] = name
				? [...kept, ...added]
				: withParents([...kept, ...added], lists[name] ?? []);
	}
	addNamedTexts(changed, [lists, target]);
	return write(changed);
}

/**
 * What the author of a step that only puts entries back knows of them: the version of the document
 * it was written at, and by the key of each from which version on they know every change.
 */
export interface Knowledge {
	at: number;
	since: Readonly<Record<string, number>>;
}
const isVersion = (value: unknown): value is number =>
	Number.isSafeInteger(value) && Number(value) >= 0;
function knowledgeOf(attr: ListAttribute, value: unknown): Knowledge | undefined {
	const { at, since } = (value ?? {}) as { at?: unknown; since?: unknown };
	if (!isVersion(at) || !since || typeof since !== 'object') return undefined;
	const known = new Map(Object.entries(since).filter(([, version]) => isVersion(version)));
	const keys = entryKeys(attr, known.keys());
	return { at, since: Object.fromEntries(keys.map((key) => [key, known.get(key) as number])) };
}

/** Sets a list attribute; its inverse undoes the change entry by entry. */
export class ListAttrStep extends DocAttrStep {
	constructor(
		attr: string,
		value: unknown,
		/** For an inverse: what the undone step left, which `value` is a change of. */
		private readonly base?: unknown,
		/** The entries the step is about, where that is not all that differ. */
		readonly own?: ReadonlySet<string>,
		/** The text that the notes, headers and footers among those had for the author of the step. */
		readonly from?: Readonly<Record<string, unknown>>,
	) {
		super(attr, value);
	}
	/** The list that undoing goes back to, where the document the step was put on lacks changes. */
	private earlier?: unknown;
	/** For a step that only puts entries back: how many unsent ones before it did not suffice. */
	rounds = 0;
	/** For such a step: what its author knows. */
	knows?: Knowledge | undefined;

	/** The same step, with the list it changes as it really was. */
	over(earlier: unknown): ListAttrStep {
		const step = new ListAttrStep(this.attr, this.value, this.base, this.own, this.from);
		step.earlier = earlier;
		step.knows = this.knows;
		return step;
	}

	/** The document's start stays where it is; saying so lets history join typing in a note or header. */
	override getMap(): StepMap {
		return this.attr.endsWith('Parts') ? new StepMap([0, 0, 0]) : StepMap.empty;
	}

	private result(current: unknown): unknown {
		if (this.base === undefined || this.base === current) return this.value;
		const own = this.own ?? changedEntries(this.attr, this.base, this.value);
		return changeEntries(codecOf(this.attr), this.base, current, this.value, own);
	}

	/** `list` with the texts that the step changed as its author had them: undoing goes back to those. */
	private withTexts(list: unknown): unknown {
		const { read, write } = codecOf(this.attr);
		const { from } = this;
		const lists = from && read(list);
		if (!lists) return list;
		for (const [name, entries] of Object.entries(lists))
			lists[name] = entries.map((entry) => {
				const blocks = from[`${name}:${entry.id}`];
				return blocks ? ({ ...entry, blocks } as Entry) : entry;
			});
		return write(lists);
	}

	override apply(doc: Node): StepResult {
		return new DocAttrStep(this.attr, this.result(doc.attrs[this.attr])).apply(doc);
	}

	override invert(doc: Node): ListAttrStep {
		const current: unknown = doc.attrs[this.attr];
		const before = this.withTexts(this.earlier ?? current);
		return new ListAttrStep(this.attr, before, this.result(current), this.own);
	}

	/**
	 * The same step for others, who apply it to the same document: it sets the whole list, and
	 * remembers which entries it is about for when it is put on top of other authors' steps.
	 */
	forOthers(doc: Node): ListAttrStep {
		const current: unknown = doc.attrs[this.attr];
		const value = this.result(current);
		const changed = changedEntries(this.attr, current, value);
		// An undo leaves entries alone that somebody changed since: it is not about those.
		const own = this.own && new Set([...changed].filter((key) => this.own!.has(key)));
		const about = own ?? changed;
		const from: Record<string, unknown> = {};
		if (mergeStories && about.size)
			for (const [key, entry] of entriesByKey(codecOf(this.attr).read(current) ?? {}))
				if (about.has(key)) from[key] = blocksOf(entry);
		const step = new ListAttrStep(this.attr, value, undefined, about, from);
		step.rounds = this.rounds;
		step.knows = this.knows;
		return step;
	}

	/** Editors and servers of an earlier version read a plain step in it. */
	override toJSON(): unknown {
		const json: object = super.toJSON();
		return this.own && this.base === undefined
			? { ...json, own: [...this.own], from: this.from, knows: this.knows }
			: json;
	}
}

/** The received `step`, which `json` says more of than a plain one holds: what it is about. */
export function receivedStep(step: Step, json: unknown): Step {
	const { own, from, knows } = (json ?? {}) as { own?: unknown; from?: unknown; knows?: unknown };
	if (!(step instanceof DocAttrStep && isListAttribute(step.attr) && Array.isArray(own)))
		return step;
	const received = new ListAttrStep(
		step.attr,
		step.value,
		undefined,
		new Set(entryKeys(step.attr, own)),
		from && typeof from === 'object' ? (from as Record<string, unknown>) : undefined,
	);
	received.knows = knowledgeOf(step.attr, knows);
	return received;
}

/** `transform` as others get it: a step that sets a list says the whole list. */
export function stepsForOthers<T extends Transform>(transform: T): T {
	const setsList = (step: Step): step is DocAttrStep =>
		step instanceof DocAttrStep && isListAttribute(step.attr);
	if (!transform.steps.some(setsList)) return transform;
	const steps = transform.steps.map((step, index): Step => {
		if (!setsList(step)) return step;
		const list = step instanceof ListAttrStep ? step : new ListAttrStep(step.attr, step.value);
		return list.forOthers(transform.docs[index]!);
	});
	return Object.create(transform, { steps: { value: steps } }) as T;
}
