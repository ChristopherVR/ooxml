import { closeHistory } from 'prosemirror-history';
import type { EditorView } from 'prosemirror-view';
import type { EditorState, Transaction } from 'prosemirror-state';
import { wordYjsPluginKey } from './yjs-commands';

/** Keep one explicit command separate from surrounding typing in both history modes. */
export function dispatchIsolatedCommand(
	state: EditorState,
	dispatch: (transaction: Transaction) => void,
	transaction: Transaction,
): void {
	if (!transaction.docChanged) return;
	const collaboration = wordYjsPluginKey.getState(state);
	collaboration?.stopCapturing();
	try {
		dispatch(closeHistory(transaction));
	} finally {
		collaboration?.stopCapturing();
	}
}

/**
 * Runs `edit`, whose changes `view` keeps the history of (the body for an edit in a header or a
 * note), as an undo step apart from what was done before and what is done next.
 */
export function runIsolatedEdit<T>(view: Pick<EditorView, 'state' | 'dispatch'>, edit: () => T): T {
	const close = () => {
		wordYjsPluginKey.getState(view.state)?.stopCapturing();
		view.dispatch(closeHistory(view.state.tr));
	};
	close();
	try {
		return edit();
	} finally {
		close();
	}
}
