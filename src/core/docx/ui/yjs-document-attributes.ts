import { Plugin, type EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { Node } from 'prosemirror-model';
import type * as Y from 'yjs';
import { ySyncPluginKey } from 'y-prosemirror';
import { isJson, jsonOf } from './json-values';
import { pageCorrections } from './section-part-data';
import { restoreReferencedNotes } from './note-parts';
import type { SharedList, StoryStore } from './yjs-shared-list';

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

/**
 * Whether note references came to, left or moved in the body. Only what differs is read: a key typed
 * costs a look at the one character, however long the document is.
 */
export function noteReferencesChanged(before: Node, after: Node): boolean {
	const start =
		before.content === after.content ? null : before.content.findDiffStart(after.content);
	const end = start === null ? null : before.content.findDiffEnd(after.content);
	if (start === null || !end) return false;
	// Equal text on both sides can make the two ends overlap the start.
	const overlap = Math.max(0, start - Math.min(end.a, end.b));
	return (
		[
			[before, end.a],
			[after, end.b],
		] as const
	).some(([doc, to]) => {
		let found = false;
		doc.nodesBetween(start, to + overlap, (node) => {
			found ||= node.type.name === 'noteReference';
			return !found;
		});
		return found;
	});
}

/** Word root attributes use a separate map because the body binding omits them. */
export function wordYjsDocumentAttributes(
	attrs: Y.Map<unknown>,
	canWrite: () => boolean,
	/** The attributes whose entries are shared one by one, by name. */
	lists: readonly SharedList[],
	/** Writes to the room as part of the undo step of the text change just made. */
	commitWithText: (action: (transaction: Y.Transaction) => void) => void,
	stories?: StoryStore,
): Plugin {
	const listOf = (key: string) => lists.find(({ attribute }) => attribute === key);
	const patch = (state: EditorState, only?: string) => {
		const tr = state.tr;
		// Undoing the first note takes the attribute out of the map; the document still holds it.
		const keys = only ? [only] : new Set([...attrs.keys(), 'noteParts']);
		const sections = listOf('sections')?.value() ?? null;
		const page = only ? {} : pageCorrections({ ...attrs.toJSON(), sections });
		for (const key of keys) {
			const list = listOf(key);
			const value = list ? (list.value() ?? null) : (page[key] ?? attrs.get(key));
			if (
				!LOCAL_DOCUMENT_ATTRIBUTES.has(key) &&
				key in (state.doc.type.spec.attrs ?? {}) &&
				state.doc.attrs[key] !== value &&
				isJson(value) &&
				jsonOf(state.doc.attrs[key]) !== jsonOf(value)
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
			const changed = (event?: unknown) => {
				if (lists.some((list) => list.writing)) return;
				const tr = patch(view.state, event ? undefined : 'noteParts');
				if (tr) {
					// Root-map notifications can precede body notifications. Project attributes
					// under the binding mutex so an older body is never written back to Yjs.
					const binding = ySyncPluginKey.getState(view.state)?.binding;
					binding?.mux(() => view.dispatch(tr));
				}
				// Once the update is in: what two editors wrote at once is then in both stores.
				if (!settling && lists.some((list) => list.behind)) {
					settling = true;
					queueMicrotask(() => {
						settling = false;
						if (!view.isDestroyed && canWrite()) for (const list of lists) list.settle();
					});
				}
			};
			const store = (next: EditorView, previous: EditorState) => {
				if (previous.doc.attrs === next.state.doc.attrs || !canWrite()) return;
				const [before, after] = [previous.doc.attrs, next.state.doc.attrs];
				const edited = lists.filter(
					(list) =>
						before[list.attribute] !== after[list.attribute] &&
						list.value() !== after[list.attribute],
				);
				for (const list of edited) list.prepare(before[list.attribute], after[list.attribute]);
				const write = (transaction: Y.Transaction) => {
					transaction.meta.set('addToHistory', thisPlugin.getState(next.state));
					for (const list of edited) list.store(before[list.attribute], after[list.attribute]);
					for (const [key, value] of Object.entries(after))
						if (
							!listOf(key) &&
							!LOCAL_DOCUMENT_ATTRIBUTES.has(key) &&
							attrs.get(key) !== value &&
							jsonOf(attrs.get(key)) !== jsonOf(value)
						)
							attrs.set(key, value);
				};
				// A note is one step with its reference, however long the two took to write.
				if (previous.doc.content === next.state.doc.content)
					attrs.doc!.transact(write, ySyncPluginKey);
				else commitWithText(write);
			};
			attrs.observe(changed);
			for (const list of lists) list.records.observe(changed);
			const unwatch = stories?.observe(() => changed(true));
			return {
				update: (next, previous) => {
					// A note counts while the body refers to it, so a reference that is pasted, moved or
					// brought back can bring its note back. The body is in the room by now.
					const moved = canWrite() && noteReferencesChanged(previous.doc, next.state.doc);
					store(next, previous);
					const notes = listOf('noteParts');
					const [was, is] = [previous.doc.attrs.noteParts, next.state.doc.attrs.noteParts];
					const lost = notes && was !== is && canWrite() ? notes.missingIn(is, was) : undefined;
					// Who undoes a paste takes its notes away, also of text that someone else has moved
					// since. Whether text still refers to one is known when the whole update is in.
					if (lost?.size)
						queueMicrotask(() => {
							const { state, isDestroyed } = view;
							const step = !isDestroyed && canWrite() && restoreReferencedNotes(state.doc, lost);
							if (step) view.dispatch(state.tr.step(step).setMeta('addToHistory', false));
						});
					if (moved) changed();
				},
				destroy: () => {
					attrs.unobserve(changed);
					unwatch?.();
					for (const list of lists) list.records.unobserve(changed);
				},
			};
		},
	});
	return thisPlugin;
}
