// Notes, comment threads, headers and footers are whole lists in one document attribute, so a step
// that sets one replaces what another author added meanwhile. When pending steps are rebased over
// received ones, both sides' entries are put together again.
import type { Node } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { isHistoryTransaction } from 'prosemirror-history';
import { DocAttrStep } from 'prosemirror-transform';
import { restoreCommentAnchors } from './comment-commands';
import { commentThreadsFromDoc } from './comment-history';
import { codecOf, noLists, withParents, type Entry } from './list-step';
import { receivedSteps } from './shared-anchors';
import { DERIVED_TRANSACTION_META } from './track-changes-mode';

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
	return withParents(
		[
			...merged,
			...mine.filter(
				(entry) =>
					!present.has(entry.id) &&
					(!before.has(entry.id) || JSON.stringify(entry) !== before.get(entry.id)),
			),
		],
		[...mine, ...theirs],
	);
}

function mergeAttribute(name: string, base: unknown, theirs: unknown, mine: unknown): unknown {
	if (theirs === base || mine === theirs) return mine;
	const { read, write } = codecOf(name);
	const [from, other, own] = [read(base), read(theirs), read(mine)];
	// A bare list and named ones are never two versions of the same.
	if (!other || !own || '' in other !== '' in own) return mine;
	const merged = noLists();
	for (const key of new Set([...Object.keys(other), ...Object.keys(own)]))
		merged[key] = mergeEntries(from?.[key] ?? [], other[key] ?? [], own[key] ?? []);
	return write(merged);
}

/** The transaction that restores received entries which the rebased local steps replaced. */
export function mergeReceivedLists(
	transactions: readonly Transaction[],
	state: EditorState,
): Transaction | null {
	const tr = state.tr;
	transactions.forEach((received, index) => {
		/** To `state`, from the document before this transaction or one inside it. */
		const mapFrom = (step: number) => (pos: number, assoc: number) =>
			transactions
				.slice(index + 1)
				.reduce(
					(at, item) => item.mapping.map(at, assoc),
					received.mapping.slice(step).map(pos, assoc),
				);
		// Undoing a comment that somebody answered leaves it, and its place in the text.
		if (
			isHistoryTransaction(received) &&
			received.steps.some((step) => step instanceof DocAttrStep && step.attr === 'commentThreads')
		)
			restoreCommentAnchors(tr, received.before, mapFrom(0));
		const count = receivedSteps(received);
		const rebased: unknown = received.getMeta('rebased');
		if (count === undefined || typeof rebased !== 'number' || !rebased) return;
		const at = (index: number): Node => received.docs[index] ?? received.doc;
		for (const name of ['noteParts', 'commentThreads', 'sectionParts']) {
			const mine: unknown = state.doc.attrs[name];
			const [base, other] = [at(rebased).attrs[name], at(rebased + count).attrs[name]];
			const merged = mergeAttribute(name, base, other, mine);
			if (merged !== mine) tr.setDocAttribute(name, merged);
		}
		// One that either side deleted while the other answered it: the other still has its place.
		const theirs = at(rebased + count);
		const without = (doc: Node) => {
			const left = new Set(commentThreadsFromDoc(doc)?.map(({ id }) => id));
			return (id: string) => !left.has(id);
		};
		restoreCommentAnchors(tr, received.before, mapFrom(0), without(theirs));
		restoreCommentAnchors(tr, theirs, mapFrom(rebased + count), without(state.doc));
	});
	if (!tr.docChanged) return null;
	return tr.setMeta(DERIVED_TRANSACTION_META, true).setMeta('addToHistory', false);
}
