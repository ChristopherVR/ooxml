// The parts of Word's Yjs mode the editor consults on every document, shared or not: the plugin
// key the binding's state lives under, its undo and redo commands, and the test for a remote
// transaction. They load no Yjs, so an editor that never shares does not download it; the binding
// (`yjs-collaboration.ts`) brings that in when a document is shared.
import { PluginKey, type Command, type Transaction } from 'prosemirror-state';
import type { WordYjsCollaboration } from './yjs-collaboration';

export const wordYjsPluginKey = new PluginKey<WordYjsCollaboration>('docx-yjs');

/** y-prosemirror's sync plugin key, known once a binding has been made. */
let syncKey: PluginKey | undefined;

/** Called by each new binding, so remote transactions are recognised without loading y-prosemirror. */
export function rememberYjsSyncKey(key: PluginKey): void {
	syncKey = key;
}

export const wordYjsUndo: Command = (state, dispatch) => {
	const binding = wordYjsPluginKey.getState(state);
	return (dispatch ? binding?.undo() : binding?.canUndo()) ?? false;
};
export const wordYjsRedo: Command = (state, dispatch) => {
	const binding = wordYjsPluginKey.getState(state);
	return (dispatch ? binding?.redo() : binding?.canRedo()) ?? false;
};

/** Remote sync transactions must bypass local revision tracking and ID repair. */
export function isWordYjsRemoteTransaction(transaction: Transaction): boolean {
	return Boolean(
		transaction.getMeta('dve-remote') || (syncKey && transaction.getMeta(syncKey)?.isChangeOrigin),
	);
}
