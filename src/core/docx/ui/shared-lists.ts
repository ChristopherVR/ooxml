// The lists of a step session (`list-step.ts`). A step sets a whole list, so one written without
// knowing another author's change takes that change back on its way. Each editor therefore keeps
// what the confirmed steps were really about, entry by entry in their order, and puts it back.
import { DocAttrStep, type Step } from 'prosemirror-transform';
import type { Node } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import {
	changedEntries,
	codecOf,
	entriesByKey,
	LIST_ATTRIBUTES,
	ListAttrStep,
	noLists,
	withParents,
	type Entry,
	type Lists,
} from './list-step';

type Attribute = (typeof LIST_ATTRIBUTES)[number];

interface Known {
	/** The entry, or as it was before it was deleted where that is known: an answer needs it. */
	entry: Entry | undefined;
	gone: boolean;
	/** The last change of it is this person's. */
	mine: boolean;
}
type Changes = ReadonlyMap<string, Known>;
/** The entries that confirmed steps changed since this editor joined, the last changed one last. */
export type SharedLists = Partial<Record<Attribute, Changes>>;

const isList = (step: Step, attribute: string): step is DocAttrStep =>
	step instanceof DocAttrStep && step.attr === attribute;

/** `changes` with what `step`, put on `before`, is about. */
function withStep(changes: Changes, step: DocAttrStep, before: unknown, mine: boolean): Changes {
	const lists = codecOf(step.attr).read(step.value);
	if (!lists) return changes;
	const own =
		(step instanceof ListAttrStep && step.own) || changedEntries(step.attr, before, step.value);
	if (!own.size) return changes;
	const [entries, earlier] = [
		entriesByKey(lists),
		entriesByKey(codecOf(step.attr).read(before) ?? {}),
	];
	const next = new Map(changes);
	for (const key of own) {
		const entry = entries.get(key) ?? next.get(key)?.entry ?? earlier.get(key);
		next.delete(key);
		next.set(key, { entry, gone: !entries.has(key), mine });
	}
	return next;
}

/** The text `value` with `changes` made to its entries. */
function withChanges(attribute: Attribute, value: unknown, changes: Changes): unknown {
	const { read, write } = codecOf(attribute);
	if (!changes.size) return value;
	const held = read(value);
	// A bare list and named ones are never two versions of the same.
	const bare = [...changes.keys()][0]!.startsWith(':');
	const lists = held && '' in held === bare ? held : noLists();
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
		if (entry && !gone) (result[key.slice(0, key.indexOf(':'))] ??= []).push(entry);
	for (const name of Object.keys(result)) result[name] = withParents(result[name]!, all);
	return write(result, changes.keys());
}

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
): SharedLists {
	const next = { ...lists };
	for (const attribute of LIST_ATTRIBUTES)
		steps.forEach((step, index) => {
			if (!isList(step, attribute)) return;
			const changes = next[attribute] ?? new Map<string, Known>();
			const restores =
				returned &&
				!(returned[index] instanceof ListAttrStep) &&
				!(step as Partial<ListAttrStep>).own?.size;
			next[attribute] = restores
				? withStep(
						changes,
						new DocAttrStep(attribute, step.value),
						withChanges(attribute, step.value, changes),
						false,
					)
				: withStep(changes, step, docs[index]?.attrs[attribute], !!returned);
		});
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
): ListAttrStep | undefined {
	const news = received.filter((step) => isList(step, attribute));
	if (!news.length) return undefined;
	const confirmed = lists[attribute] ?? new Map<string, Known>();
	const pending = unsent.filter((step) => isList(step, attribute)) as ListAttrStep[];
	let changes = confirmed;
	for (const step of pending) changes = withStep(changes, step, latest, true);
	const settled = withChanges(attribute, latest, changes);
	const wrong = changedEntries(attribute, doc.attrs[attribute], settled);
	if (!wrong.size || !(pending.length || [...wrong].some((key) => confirmed.get(key)?.mine)))
		return undefined;
	const step = new ListAttrStep(attribute, settled, undefined, new Set());
	const restoring = pending.every(({ own }) => !own?.size);
	if (restoring) step.rounds = Math.max(0, ...pending.map(({ rounds }) => rounds + 1));
	const bare = news.some((item) => !(item instanceof ListAttrStep));
	return bare && step.rounds > MAX_ROUNDS ? undefined : step;
}

/**
 * Tells the steps of this person that `tr` put back on top of received ones, from the step at
 * `start` on, what they changed: the list below them can lack changes that undoing them needs.
 */
export function knowEarlierLists(tr: Transaction, start: number, lists: SharedLists): void {
	const latest = tr.docs[start];
	if (!latest) return;
	for (const attribute of LIST_ATTRIBUTES) {
		let changes = lists[attribute];
		if (!changes) continue;
		for (let index = start; index < tr.steps.length; index++) {
			const step = tr.steps[index]!;
			if (!(step instanceof ListAttrStep) || step.attr !== attribute) continue;
			tr.steps[index] = step.over(withChanges(attribute, latest.attrs[attribute], changes));
			changes = withStep(changes, step, latest.attrs[attribute], true);
		}
	}
}
