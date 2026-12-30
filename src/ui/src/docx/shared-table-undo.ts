// A row, column or table we added can now contain another author's text. Ask before
// committing its inverse, while cancelling can still leave both history stacks intact.
import { undo } from 'prosemirror-history';
import type { Command } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { isSharedDocument, wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { confirmDialog } from '../dialog/message-dialogs';
import { localeOf, translate } from './localization';

const pending = new WeakSet<EditorView>();

async function confirmUndo(view: EditorView, proceed: () => void): Promise<void> {
	if (pending.has(view)) return;
	pending.add(view);
	const { doc } = view.state;
	const locale = localeOf(view.dom);
	try {
		const confirmed = await confirmDialog({
			host: view.dom,
			title: translate(locale, 'Undo'),
			message: translate(locale, 'tableUndo.peerText'),
			confirmLabel: translate(locale, 'Undo'),
			cancelLabel: translate(locale, 'Cancel'),
			tone: 'danger',
		});
		// A new edit or a change of document invalidates this confirmation.
		if (confirmed && !view.isDestroyed && view.editable && view.state.doc === doc) proceed();
	} finally {
		pending.delete(view);
	}
}

export const editorUndo: Command = (state, dispatch, view) => {
	const room = wordYjsPluginKey.getState(state);
	if (!dispatch) return room ? room.canUndo() : undo(state);
	const ask = (proceed: () => void) => {
		if (view) void confirmUndo(view, proceed);
	};
	if (room) return room.undo(view ? ask : undefined);
	if (!isSharedDocument(state)) return undo(state, dispatch, view);
	return undo(
		state,
		(tr) => {
			if (state.plugins.some(({ spec }) => spec.undoRemovesPeerTableText?.(tr)))
				ask(() => dispatch(tr));
			else dispatch(tr);
		},
		view,
	);
};
