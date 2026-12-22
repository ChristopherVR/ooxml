// Notes, comment threads, headers and footers are whole lists in one document attribute. In a step
// session a step sets the whole list, for others too, but undoing it takes back only the entries it
// changed: what co-authors did to the others meanwhile stays.
import type { Node } from 'prosemirror-model';
import { DocAttrStep, type Step, type StepResult, type Transform } from 'prosemirror-transform';
import { parseJson } from './note-data';
import { sectionPartLists } from './section-part-data';

export type Entry = { id: string; parentId?: unknown };
export type Lists = Record<string, Entry[]>;
/** How an attribute's text is taken apart into lists by name, and put together again. */
export interface ListCodec {
	read(text: unknown): Lists | undefined;
	write(lists: Lists): string;
}

const isEntry = (value: unknown): value is Entry => typeof (value as Entry | null)?.id === 'string';

/** Lists by name: one that a peer names `constructor` is a list like any other. */
export const noLists = (): Lists => Object.create(null) as Lists;

const LISTS: ListCodec = {
	/** The lists a text holds by name (a bare list has none), without whatever is no entry. */
	read(text) {
		const value = parseJson(text);
		if (!value || typeof value !== 'object') return undefined;
		const lists = noLists();
		for (const [name, list] of Object.entries(Array.isArray(value) ? { '': value } : value))
			if (Array.isArray(list)) lists[name] = list.filter(isEntry);
		return lists;
	},
	write: (lists) => JSON.stringify(lists[''] ?? lists),
};
export const codecOf = (attr: string): ListCodec =>
	attr === 'sectionParts' ? sectionPartLists : LISTS;

/**
 * `entries` with the comments that ones among them answer, taken from `all` where they are gone:
 * an answer without its comment would be shown nowhere.
 */
export function withParents(entries: Entry[], all: readonly Entry[]): Entry[] {
	const held = new Set(entries.map(({ id }) => id));
	return entries.flatMap((entry) => {
		const parent = all.find(({ id }) => id === entry.parentId);
		if (!parent || held.has(parent.id)) return [entry];
		held.add(parent.id);
		return [parent, entry];
	});
}

/** Each entry's text, by the name of its list and its id. */
function textsOf(lists: Lists): Map<string, string> {
	const texts = new Map<string, string>();
	for (const [name, list] of Object.entries(lists))
		for (const entry of list) texts.set(`${name}:${entry.id}`, JSON.stringify(entry));
	return texts;
}

function changedEntries(attr: string, from: unknown, to: unknown): ReadonlySet<string> {
	const { read } = codecOf(attr);
	const [before, after] = [textsOf(read(from) ?? {}), textsOf(read(to) ?? {})];
	return new Set(
		[...before.keys(), ...after.keys()].filter((key) => before.get(key) !== after.get(key)),
	);
}

/**
 * `current` with the change from `base` to `value` made to the entries of `own`. One that somebody
 * changed or deleted since `base` stays as it is, unless the change takes it out.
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
	const [before, now] = [textsOf(read(base) ?? {}), textsOf(lists)];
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
			return [now.get(key) === before.get(key) ? next : entry];
		});
		if (lists[name] || added.length)
			changed[name] = withParents([...kept, ...added], lists[name] ?? []);
	}
	return write(changed);
}

/** Sets a list attribute; its inverse undoes the change entry by entry. */
export class ListAttrStep extends DocAttrStep {
	constructor(
		attr: string,
		value: unknown,
		/** For an inverse: what the undone step left, which `value` is a change of. */
		private readonly base?: unknown,
		/** The entries the step is about, where that is not all that differ. */
		private readonly own?: ReadonlySet<string>,
	) {
		super(attr, value);
	}

	protected create(value: unknown, base?: unknown, own?: ReadonlySet<string>): ListAttrStep {
		return new ListAttrStep(this.attr, value, base, own);
	}

	private result(current: unknown): unknown {
		if (this.base === undefined || this.base === current) return this.value;
		const own = this.own ?? changedEntries(this.attr, this.base, this.value);
		return changeEntries(codecOf(this.attr), this.base, current, this.value, own);
	}

	override apply(doc: Node): StepResult {
		return new DocAttrStep(this.attr, this.result(doc.attrs[this.attr])).apply(doc);
	}

	override invert(doc: Node): ListAttrStep {
		const current: unknown = doc.attrs[this.attr];
		return this.create(current, this.result(current), this.own);
	}

	/**
	 * The same step for others, who apply it to the same document: it sets the whole list, and
	 * remembers which entries it is about for when it is put on top of other authors' steps.
	 */
	forOthers(doc: Node): ListAttrStep {
		const current: unknown = doc.attrs[this.attr];
		const value = this.result(current);
		return this.create(value, undefined, this.own ?? changedEntries(this.attr, current, value));
	}
}

/** `transform` as others get it: a step that sets a list says the whole list. */
export function stepsForOthers<T extends Transform>(transform: T): T {
	if (!transform.steps.some((step) => step instanceof ListAttrStep)) return transform;
	const steps = transform.steps.map((step, index): Step =>
		step instanceof ListAttrStep ? step.forOthers(transform.docs[index]!) : step,
	);
	return Object.create(transform, { steps: { value: steps } }) as T;
}
