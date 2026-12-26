// Notes, comment threads, headers and footers are whole lists in one document attribute, so a step
// that sets one replaces what another author added meanwhile. When steps are received, both sides'
// entries are put together again (`shared-lists.ts`).
import type { Node } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { isHistoryTransaction } from 'prosemirror-history';
import { DocAttrStep, type Step } from 'prosemirror-transform';
import { restoreCommentAnchors } from './comment-commands';
import { commentThreadsFromDoc } from './comment-history';
import { LIST_ATTRIBUTES } from './list-step';
import { pageCorrections } from './section-part-data';
import { receivedSteps } from './shared-anchors';
import { settledList, type Origin, type SharedLists } from './shared-lists';
import { DERIVED_TRANSACTION_META } from './track-changes-mode';

/** The transaction that restores received entries which the rebased local steps replaced. */
export function mergeReceivedLists(
	transactions: readonly Transaction[],
	state: EditorState,
	lists: SharedLists,
	unsent: readonly Step[],
	origin: Origin,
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
		if (count === undefined || !received.docChanged || typeof rebased !== 'number') return;
		const at = (index: number): Node => received.docs[index] ?? received.doc;
		const theirs = at(rebased + count);
		for (const name of LIST_ATTRIBUTES) {
			const steps = received.steps.slice(rebased, rebased + count);
			const latest: unknown = theirs.attrs[name];
			const restored = settledList(name, lists, latest, steps, unsent, tr.doc, origin);
			if (restored) tr.step(restored);
		}
		if (!rebased) return;
		// One that either side deleted while the other answered it: the other still has its place.
		const without = (doc: Node) => {
			const left = new Set(commentThreadsFromDoc(doc)?.map(({ id }) => id));
			return (id: string) => !left.has(id);
		};
		restoreCommentAnchors(tr, received.before, mapFrom(0), without(theirs));
		restoreCommentAnchors(tr, theirs, mapFrom(rebased + count), without(state.doc));
	});
	// Steps put back on top of others', or an undo, can set only some of the page's attributes.
	const partial = (item: Transaction) =>
		item.docChanged && (Boolean(item.getMeta('rebased')) || isHistoryTransaction(item));
	if (transactions.some(partial))
		for (const [name, value] of Object.entries(pageCorrections(tr.doc.attrs)))
			tr.setDocAttribute(name, value);
	if (!tr.docChanged) return null;
	return tr.setMeta(DERIVED_TRANSACTION_META, true).setMeta('addToHistory', false);
}
