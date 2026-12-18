import { Plugin, type EditorState } from 'prosemirror-state';
import type * as Y from 'yjs';
import { ySyncPluginKey } from 'y-prosemirror';
import type { SharedNoteParts } from './yjs-note-parts';

/**
 * Document attributes kept out of the room: comment threads have their own shared maps, and the
 * document properties, package information and source style catalogs stay on this device.
 */
export const LOCAL_DOCUMENT_ATTRIBUTES: ReadonlySet<string> = new Set([
	'commentThreads',
	'documentInformation',
	'mailMerge',
	'styleCatalogs',
]);

/** Word root attributes use a separate map because the body binding omits them. */
export function wordYjsDocumentAttributes(
	attrs: Y.Map<unknown>,
	canWrite: () => boolean,
	notes: SharedNoteParts,
	/** Writes to the room as part of the undo step of the text change just made. */
	commitWithText: (action: (transaction: Y.Transaction) => void) => void,
): Plugin {
	const patch = (state: EditorState) => {
		const tr = state.tr;
		for (const [key, stored] of attrs.entries()) {
			const value = key === 'noteParts' ? notes.value() : stored;
			if (
				!LOCAL_DOCUMENT_ATTRIBUTES.has(key) &&
				key in (state.doc.type.spec.attrs ?? {}) &&
				state.doc.attrs[key] !== value &&
				JSON.stringify(state.doc.attrs[key]) !== JSON.stringify(value)
			)
				tr.setDocAttribute(key, value);
		}
		return tr.steps.length ? tr.setMeta('dve-remote', true).setMeta('addToHistory', false) : null;
	};
	const thisPlugin = new Plugin({
		state: { init: () => true, apply: (tr) => tr.getMeta('addToHistory') !== false },
		appendTransaction: (transactions, _old, state) =>
			transactions.some((tr) => tr.getMeta(ySyncPluginKey)) ? patch(state) : null,
		view: (view) => {
			let settling = false;
			const changed = () => {
				if (notes.writing) return;
				const tr = patch(view.state);
				if (tr) {
					// Root-map notifications can precede body notifications. Project attributes
					// under the binding mutex so an older body is never written back to Yjs.
					const binding = ySyncPluginKey.getState(view.state)?.binding;
					binding?.mux(() => view.dispatch(tr));
				}
				// Once the update is in: what two editors wrote at once is then in both stores.
				if (notes.behind && !settling) {
					settling = true;
					queueMicrotask(() => {
						settling = false;
						if (!view.isDestroyed && canWrite()) notes.settle();
					});
				}
			};
			attrs.observe(changed);
			const unobserveNotes = notes.observe(changed);
			return {
				update: (next, previous) => {
					if (previous.doc.attrs === next.state.doc.attrs || !canWrite()) return;
					const noteParts: unknown = next.state.doc.attrs.noteParts;
					const notesEdited =
						previous.doc.attrs.noteParts !== noteParts && notes.value() !== noteParts;
					if (notesEdited) notes.prepare(previous.doc.attrs.noteParts, noteParts);
					const write = (transaction: Y.Transaction) => {
						transaction.meta.set('addToHistory', thisPlugin.getState(next.state));
						if (notesEdited) notes.store(previous.doc.attrs.noteParts, noteParts);
						for (const [key, value] of Object.entries(next.state.doc.attrs))
							if (
								key !== 'noteParts' &&
								!LOCAL_DOCUMENT_ATTRIBUTES.has(key) &&
								attrs.get(key) !== value &&
								JSON.stringify(attrs.get(key)) !== JSON.stringify(value)
							)
								attrs.set(key, value);
					};
					// A note is one step with its reference, however long the two took to write.
					if (previous.doc.content === next.state.doc.content)
						attrs.doc!.transact(write, ySyncPluginKey);
					else commitWithText(write);
				},
				destroy: () => {
					attrs.unobserve(changed);
					unobserveNotes();
				},
			};
		},
	});
	return thisPlugin;
}
