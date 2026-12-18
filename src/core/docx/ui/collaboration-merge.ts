// Notes and comment threads are whole lists in one document attribute, so a step that sets one
// replaces what another author added meanwhile. When pending steps are rebased over received ones,
// both sides' entries are put together again.
import type { Node } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { DERIVED_TRANSACTION_META } from './track-changes-mode';

/** On a received transaction: how many of its steps came from the other authors. */
export const RECEIVED_STEPS_META = 'docx-received-steps';

type Entry = { id: string };
type Lists = Record<string, Entry[]>;

function lists(value: unknown): Lists | undefined {
	if (typeof value !== 'string') return undefined;
	const parsed: unknown = JSON.parse(value);
	return Array.isArray(parsed) ? { '': parsed } : (parsed as Lists);
}

/** `mine` and `theirs`, two changes of `base`: an entry both changed is as mine has it. */
export function mergeEntries(base: Entry[], theirs: Entry[], mine: Entry[]): Entry[] {
	const text = (entries: Entry[]) =>
		new Map(entries.map((entry) => [entry.id, JSON.stringify(entry)]));
	const before = text(base);
	const own = new Map(mine.map((entry) => [entry.id, entry]));
	const merged = theirs.flatMap((entry) => {
		const held = own.get(entry.id);
		if (!held) return before.has(entry.id) ? [] : [entry];
		return [JSON.stringify(held) === before.get(entry.id) ? entry : held];
	});
	const present = new Set(theirs.map((entry) => entry.id));
	return [
		...merged,
		...mine.filter(
			(entry) =>
				!present.has(entry.id) &&
				(!before.has(entry.id) || JSON.stringify(entry) !== before.get(entry.id)),
		),
	];
}

function mergeAttribute(base: unknown, theirs: unknown, mine: unknown): unknown {
	if (theirs === base || mine === theirs) return mine;
	const [from, other, own] = [lists(base), lists(theirs), lists(mine)];
	if (!other || !own) return mine;
	const merged: Lists = {};
	for (const key of new Set([...Object.keys(other), ...Object.keys(own)]))
		merged[key] = mergeEntries(from?.[key] ?? [], other[key] ?? [], own[key] ?? []);
	return JSON.stringify('' in merged ? merged[''] : merged);
}

/** The transaction that restores received entries which the rebased local steps replaced. */
export function mergeReceivedLists(
	transactions: readonly Transaction[],
	state: EditorState,
): Transaction | null {
	const tr = state.tr;
	for (const received of transactions) {
		const count: unknown = received.getMeta(RECEIVED_STEPS_META);
		const rebased: unknown = received.getMeta('rebased');
		if (typeof count !== 'number' || typeof rebased !== 'number' || !rebased) continue;
		const at = (index: number): Node => received.docs[index] ?? received.doc;
		for (const name of ['noteParts', 'commentThreads']) {
			const mine: unknown = state.doc.attrs[name];
			const merged = mergeAttribute(at(rebased).attrs[name], at(rebased + count).attrs[name], mine);
			if (merged !== mine) tr.setDocAttribute(name, merged);
		}
	}
	if (!tr.docChanged) return null;
	return tr.setMeta(DERIVED_TRANSACTION_META, true).setMeta('addToHistory', false);
}
