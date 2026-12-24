// The place in the editor's state for what others wrote into the open document while the user has
// steps to undo (`live/others.ts`, which loads with the first such change). Nothing until then.
import { isHistoryTransaction } from 'prosemirror-history';
import { Plugin, PluginKey, type EditorState, type Transaction } from 'prosemirror-state';

export interface OthersChanges {
	/** What it is after `tr`. */
	apply(tr: Transaction): OthersChanges;
	/** Puts back what an undo or redo took away of it. */
	restore(
		transactions: readonly Transaction[],
		before: EditorState,
		state: EditorState,
	): Transaction | null;
}

export const othersChangesKey = new PluginKey<OthersChanges | undefined>('docx-others-changes');

export const othersChangesPlugin = (): Plugin<OthersChanges | undefined> =>
	new Plugin<OthersChanges | undefined>({
		key: othersChangesKey,
		state: {
			init: () => undefined,
			apply: (tr, value) =>
				(tr.getMeta(othersChangesKey) as OthersChanges | undefined) ?? value?.apply(tr),
		},
		appendTransaction: (transactions, before, state) =>
			transactions.some(
				(tr) => tr.docChanged && isHistoryTransaction(tr) && !tr.getMeta(othersChangesKey),
			)
				? (othersChangesKey.getState(before)?.restore(transactions, before, state) ?? null)
				: null,
	});
