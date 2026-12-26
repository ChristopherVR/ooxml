// The lists of a step session (`list-step.ts`). A step sets a whole list, so one written without
// knowing another author's change takes that change back on its way. Each editor therefore keeps
// what the confirmed steps were really about, entry by entry in their order, and puts it back.
import { DocAttrStep, type Step } from 'prosemirror-transform';
import type { Node } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import {
	blocksOf,
	changedEntries,
	codecOf,
	entriesByKey,
	entryKeys,
	LIST_ATTRIBUTES,
	ListAttrStep,
	listNameOf,
	noLists,
	withParents,
	withText,
	type Entry,
	type Lists,
} from './list-step';

type Attribute = (typeof LIST_ATTRIBUTES)[number];

interface Known {
	/** The entry, or as it was before it was deleted where that is known: an answer needs it. */
	entry: Entry | undefined;
	gone: boolean;
	/** The last change of it is this person's, or one of those that its text is made of. */
	mine: boolean;
	/**
	 * From which version of the document on every change of its text is known: 0 for all of them. Who
	 * joined later began with what the document said then, which a list that crossed another can have
	 * taken something from.
	 */
	since: number;
	/**
	 * Who changed it last, and the versions that had that change and the last one by another, which
	 * can have been any before this person joined.
	 */
	by: string;
	at: number;
	before: number;
}
type Changes = ReadonlyMap<string, Known>;
/** The entries that confirmed steps changed since this editor joined, the last changed one last. */
export type SharedLists = Partial<Record<Attribute, Changes>> & {
	/** The lists as the last confirmed steps set them. */
	latest?: Partial<Record<Attribute, unknown>>;
};
/** Where confirmed steps are from. */
export interface Origin {
	clientId: string;
	/** The version of the document before them. */
	version: number;
	/** The one that this editor joined at. */
	joined: number;
}

const isList = (step: Step, attribute: string): step is DocAttrStep =>
	step instanceof DocAttrStep && step.attr === attribute;

const sameBlocks = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);

/** Adds what `step`, put on `before`, is about to `changes`. */
function addStep(
	attribute: Attribute,
	changes: Map<string, Known>,
	step: DocAttrStep,
	before: unknown,
	mine: boolean,
	{ clientId, version, joined }: Origin,
): void {
	const { read } = codecOf(attribute);
	const lists = read(step.value);
	if (!lists) return;
	const own = entryKeys(
		attribute,
		(step instanceof ListAttrStep && step.own) || changedEntries(attribute, before, step.value),
	);
	if (!own.length) return;
	const [entries, earlier] = [entriesByKey(lists), entriesByKey(read(before) ?? {})];
	for (const key of own) {
		const [entry, shown] = [entries.get(key), earlier.get(key)];
		// The author of the step wrote in the text as it was for them; what others wrote is in it too.
		const from = step instanceof ListAttrStep ? step.from?.[key] : undefined;
		let known = changes.get(key);
		let since = known?.since ?? joined;
		// Of a text that is not known from its start, the document says more while nothing crosses.
		if (known && since && !known.mine && !known.gone && from && sameBlocks(from, blocksOf(shown))) {
			known = { ...known, entry: shown };
			since = version;
		}
		const last = known?.entry ?? shown;
		const merged = withText(last, from, entry);
		changes.delete(key);
		changes.set(key, {
			entry: merged ?? entry ?? last,
			gone: !entry,
			// Everybody who wrote in a text sees to it that the document has all of it.
			mine: mine || (!!merged && !!known?.mine),
			since: entry && !from ? 0 : since,
			by: clientId,
			at: version + 1,
			before: known ? (known.by === clientId ? known.before : known.at) : joined,
		});
	}
}

/**
 * Takes from `step`, by which `clientId` only puts entries back, what its author knows better, and
 * sees to it that they are told where this person does. A step written without a later change of the
 * entry says nothing of it, and whether an entry was deleted is never up to such a step.
 */
function heed(
	attribute: Attribute,
	changes: Map<string, Known>,
	{ knows, value }: ListAttrStep,
	clientId: string,
): void {
	if (!knows) return;
	const entries = entriesByKey(codecOf(attribute).read(value) ?? {});
	for (const [key, since] of Object.entries(knows.since)) {
		const [known, entry] = [changes.get(key), entries.get(key)];
		if (!known || known.gone || !entry) continue;
		if ((known.by === clientId ? known.before : known.at) > knows.at) continue;
		const [said, own] = [JSON.stringify(entry), JSON.stringify(known.entry)];
		if (said === own) continue;
		const more = said.length - own.length || (said > own ? 1 : -1);
		const better = since === known.since ? known.since > 0 && more > 0 : since < known.since;
		changes.set(key, better ? { ...known, entry, since } : { ...known, mine: true });
	}
}

/** The text `value` with `changes` made to its entries. */
function withChanges(attribute: Attribute, value: unknown, changes: Changes): unknown {
	const { read, write } = codecOf(attribute);
	if (!changes.size) return value;
	const held = read(value);
	// A bare list and named ones are never two versions of the same.
	const lists = held && '' in held === (attribute === 'commentThreads') ? held : noLists();
	const left = new Map(changes);
	const result: Lists = lists;
	const all = [...changes.values()]
		.flatMap(({ entry }) => entry ?? [])
		.concat(...Object.values(lists));
	for (const [name, list] of Object.entries(lists))
		result[name] = list.flatMap((entry) => {
			const key = `${name}:${entry.id}`;
			const change = left.get(key);
			left.delete(key);
			if (!change) return [entry];
			return change.gone ? [] : (change.entry ?? []);
		});
	for (const [key, { entry, gone }] of left)
		if (entry && !gone) (result[listNameOf(key)] ??= []).push(entry);
	// Only comments, which are a bare list, answer one another.
	if (result['']) result[''] = withParents(result[''], all);
	return write(result);
}

/**
 * How many entries of a list are remembered. Of those changed longest ago, what the confirmed
 * document says counts from then on, as it does for whoever joins now.
 */
const MAX_CHANGES = 10_000;

/**
 * The confirmed changes after `steps`, put on `docs`, or this person's own, `returned` by the
 * server. One of an earlier version leaves out what a step is about: the others then take whatever
 * it changes for its author's, so this editor does the same with one that only put entries back.
 */
export function confirmLists(
	lists: SharedLists,
	steps: readonly Step[],
	docs: readonly Node[],
	returned?: readonly Step[],
	origin: Origin = { clientId: '', version: 0, joined: 0 },
): SharedLists {
	const next = { ...lists, latest: { ...lists.latest } };
	for (const attribute of LIST_ATTRIBUTES) {
		if (!steps.some((step) => isList(step, attribute))) continue;
		const changes = new Map(lists[attribute]);
		steps.forEach((step, index) => {
			if (!isList(step, attribute)) return;
			const from = { ...origin, version: origin.version + index };
			const before: unknown = returned ? next.latest[attribute] : docs[index]?.attrs[attribute];
			next.latest[attribute] = step.value;
			const restores =
				returned &&
				!(returned[index] instanceof ListAttrStep) &&
				!(step as Partial<ListAttrStep>).own?.size;
			if (restores)
				addStep(
					attribute,
					changes,
					new DocAttrStep(attribute, step.value),
					withChanges(attribute, step.value, changes),
					false,
					from,
				);
			else if (step instanceof ListAttrStep && step.own?.size === 0) {
				if (!returned) heed(attribute, changes, step, origin.clientId);
			} else addStep(attribute, changes, step, before, !!returned, from);
		});
		for (const key of changes.keys()) {
			if (changes.size <= MAX_CHANGES) break;
			changes.delete(key);
		}
		next[attribute] = changes;
	}
	return next;
}

/** Where no step says what it is about, editors could put back each other's lists for ever. */
const MAX_ROUNDS = 8;

/**
 * The step that sets the list as it is after the confirmed steps, of which `received` are the last,
 * and this person's `unsent` ones, where `doc` does not say so and it is up to this editor to say
 * it: it has steps on their way that were written without the others', or the change taken back is
 * this person's. The step only puts entries back: a later change of them by anybody wins over it.
 */
export function settledList(
	attribute: Attribute,
	lists: SharedLists,
	latest: unknown,
	received: readonly Step[],
	unsent: readonly Step[],
	doc: Node,
	origin: Origin,
): ListAttrStep | undefined {
	const news = received.filter((step) => isList(step, attribute));
	if (!news.length) return undefined;
	const confirmed = lists[attribute];
	const pending = unsent.filter((step) => isList(step, attribute)) as ListAttrStep[];
	const changes = new Map(confirmed);
	for (const step of pending) addStep(attribute, changes, step, latest, true, origin);
	const { read } = codecOf(attribute);
	const [shown, here] = [latest, doc.attrs[attribute]].map((value) =>
		entriesByKey(read(value) ?? {}),
	) as [Map<string, Entry>, Map<string, Entry>];
	// It is up to who wrote in a text to say it where this person does not know it from its start.
	// With a step on its way that says something else they say what they know, not what the document
	// said last: several who repeat that after one another would never come to rest.
	for (const [key, { since, mine, gone }] of changes)
		if (since && !mine && !gone && shown.has(key) && sameBlocks(shown.get(key), here.get(key)))
			changes.delete(key);
	const settled = withChanges(attribute, latest, changes);
	const wrong = changedEntries(attribute, doc.attrs[attribute], settled);
	if (!wrong.size || !(pending.length || [...wrong].some((key) => confirmed?.get(key)?.mine)))
		return undefined;
	const step = new ListAttrStep(attribute, settled, undefined, new Set());
	const known = [...wrong].flatMap((key) => {
		const change = changes.get(key);
		return change ? [[key, change.since] as const] : [];
	});
	step.knows = { at: origin.version, since: Object.fromEntries(known) };
	const restoring = pending.every(({ own }) => !own?.size);
	if (restoring) step.rounds = Math.max(0, ...pending.map(({ rounds }) => rounds + 1));
	const bare = news.some((item) => !(item instanceof ListAttrStep));
	return bare && step.rounds > MAX_ROUNDS ? undefined : step;
}

/**
 * Tells the steps of this person that `tr` put back on top of received ones, from the step at
 * `start` on, what they changed: the list below them can lack changes that undoing them needs.
 */
export function knowEarlierLists(
	tr: Transaction,
	start: number,
	lists: SharedLists,
	origin: Origin,
): void {
	const latest = tr.docs[start];
	if (!latest) return;
	for (const attribute of LIST_ATTRIBUTES) {
		if (!lists[attribute]) continue;
		const changes = new Map(lists[attribute]);
		for (let index = start; index < tr.steps.length; index++) {
			const step = tr.steps[index]!;
			if (!(step instanceof ListAttrStep) || step.attr !== attribute) continue;
			tr.steps[index] = step.over(withChanges(attribute, latest.attrs[attribute], changes));
			addStep(attribute, changes, step, latest.attrs[attribute], true, origin);
		}
	}
}
