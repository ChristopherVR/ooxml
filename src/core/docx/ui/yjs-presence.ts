import { Plugin, type EditorState, type Transaction } from 'prosemirror-state';
import { Mapping } from 'prosemirror-transform';
import type { DecorationAttrs, DecorationSet } from 'prosemirror-view';
import { yCursorPlugin, yCursorPluginKey, ySyncPluginKey } from 'y-prosemirror';
import { roomBody } from './yjs-table-projection';
import type { CollabSession } from '../../collab/index';

export interface WordYjsPresenceOptions {
	cursorBuilder(user: unknown, clientId: number): HTMLElement;
	selectionBuilder(user: unknown, clientId: number): DecorationAttrs;
}

/** Relative cursor/selection positions over the shared session's awareness transport.
 * The UI owns the DOM builders and localized labels. */
export function wordYjsPresencePlugin(
	session: CollabSession,
	options: WordYjsPresenceOptions,
): Plugin {
	const cursor: Plugin<DecorationSet> = yCursorPlugin(session.awareness, {
		...options,
		getSelection(state: EditorState) {
			const full = roomBody(state);
			return full ? state.selection.map(full.doc, full.mapping) : state.selection;
		},
	});
	const field = cursor.spec.state!;
	// Awareness updates rebuild decorations in room coordinates. Let the
	// cursor plugin draw against the full body before mapping to the view.
	function draw(state: EditorState, render: (raw: EditorState) => DecorationSet) {
		const full = roomBody(state);
		if (!full) return render(state);
		const raw: EditorState = Object.assign(Object.create(state), { doc: full.doc });
		// DecorationSet reads changed ranges in forward order. Give it the
		// deletion steps themselves instead of inverted insertion ranges.
		const maps = full.steps.map((step, index) => step.invert(full.docs[index]!).getMap());
		return render(raw).map(new Mapping(maps.reverse()), state.doc);
	}
	return new Plugin<DecorationSet>({
		...cursor.spec,
		state: {
			init: (config, state) => draw(state, (raw) => field.init.call(cursor, config, raw)),
			apply(tr, previous, old, state) {
				const apply = (next: EditorState) => field.apply.call(cursor, tr, previous, old, next);
				return tr.getMeta(yCursorPluginKey)?.awarenessUpdated ||
					ySyncPluginKey.getState(state)?.isChangeOrigin
					? draw(state, apply)
					: apply(state);
			},
		},
	});
}

export function refreshWordYjsPresence(state: EditorState): Transaction {
	return state.tr.setMeta(yCursorPluginKey, { awarenessUpdated: true });
}
