// The lists of a room in one editor: those defined here (a paste, the list buttons, "1. " typed, a
// building block) are given to the others, and theirs are added to this document's numbering. Part
// of the collaboration stack.
import { LIST_NOT_SHARED_MESSAGE } from 'ooxml-core/collab';
import { sharedNumbering, type WordYjsLists } from 'ooxml-core/docx/shared-lists';
import { Plugin } from 'prosemirror-state';
import type { EditorCore } from './editor-core';
import { reportLeftOut } from './left-out-notice';

/** The rooms whose user knows that a list of theirs is not shared. */
const told = new WeakSet<WordYjsLists>();

/** The lists the room already has, before the document is first drawn. */
export function installRoomLists(core: EditorCore, lists: WordYjsLists): void {
	const model = lists.install(core.model);
	core.model = { ...model, numberingCatalog: sharedNumbering(model.numberingCatalog) };
}

/** Before the plugin that writes the text to the room, so that a list is there before its items. */
export function sharedListsPlugin(core: EditorCore, lists: WordYjsLists): Plugin {
	return new Plugin({
		view: (view) => {
			let published: object | undefined;
			const publish = () => {
				const { numberingCatalog } = core.model;
				if (numberingCatalog === published || !lists.canWrite()) return;
				published = numberingCatalog;
				if (lists.publish(core.model, core.loaded?.model.numberingCatalog) || told.has(lists))
					return;
				told.add(lists);
				reportLeftOut(core, [LIST_NOT_SHARED_MESSAGE]);
			};
			let waiting = false;
			const stop = lists.observe(() => {
				const model = lists.install(core.model);
				if (model === core.model) return;
				core.model = model;
				if (waiting) return;
				waiting = true;
				// Once the text of the same change is in: a view behind the room would write its old text.
				queueMicrotask(() => {
					waiting = false;
					if (view.isDestroyed) return;
					view.dispatch(view.state.tr.setMeta('addToHistory', false));
					core.parts.refreshReviewDisplay();
					core.pages.relayout();
				});
			});
			publish();
			return { update: publish, destroy: stop };
		},
	});
}
