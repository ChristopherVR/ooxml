// The lists of a room in one editor: those defined here (a paste, the list buttons, "1. " typed, a
// building block) are given to the others, and theirs are added to this document's numbering. Part
// of the collaboration stack.
import { sharedNumbering, type WordYjsCollaboration } from 'ooxml-core/docx/ui';
import { Plugin } from 'prosemirror-state';
import type { EditorCore } from './editor-core';

/** The lists the room already has, before the document is first drawn. */
export function installRoomLists(core: EditorCore, binding: WordYjsCollaboration): void {
	const model = binding.listDefinitions.install(core.model);
	core.model = { ...model, numberingCatalog: sharedNumbering(model.numberingCatalog) };
}

/** Before the plugin that writes the text to the room, so that a list is there before its items. */
export function sharedListsPlugin(core: EditorCore, binding: WordYjsCollaboration): Plugin {
	return new Plugin({
		view: (view) => {
			const { listDefinitions: lists } = binding;
			let published: object | undefined;
			const publish = () => {
				const { numberingCatalog } = core.model;
				if (numberingCatalog === published || !binding.session.canWrite()) return;
				published = numberingCatalog;
				lists.publish(core.model, core.loaded?.model.numberingCatalog);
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
