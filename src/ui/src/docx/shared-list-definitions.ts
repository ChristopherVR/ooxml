// The lists of a room in one editor: those defined here (a paste, the list buttons, "1. " typed, a
// building block) are given to the others, and theirs are added to this document's numbering. Part
// of the collaboration stack.
import { LIST_NOT_RECEIVED_MESSAGE, LIST_NOT_SHARED_MESSAGE } from 'ooxml-core/collab';
import { sharedNumbering, type WordYjsLists } from 'ooxml-core/docx/shared-lists';
import { Plugin } from 'prosemirror-state';
import type { EditorCore } from './editor-core';
import { reportLeftOut } from './left-out-notice';

/** The rooms whose user knows that a list of theirs is not shared. */
const told = new WeakSet<WordYjsLists>();
/** The rooms whose user knows that others have a list which did not come. */
const missed = new WeakSet<WordYjsLists>();

/** How long a definition can take after its paragraphs before anything is said. */
export const LIST_WAIT_MS = 10_000;

/** The lists the room already has, before the document is first drawn. */
export function installRoomLists(core: EditorCore, lists: WordYjsLists): void {
	const model = lists.install(core.model);
	core.model = {
		...model,
		numberingCatalog: sharedNumbering(model.numberingCatalog, core.fileLists),
	};
}

/**
 * Says once in a room that paragraphs are in a list nobody has given a definition. A definition can
 * come later than its paragraphs: a list has to be missing at two looks, a wait apart.
 */
function watchMissing(core: EditorCore, lists: WordYjsLists): { look(): void; stop(): void } {
	let timer: ReturnType<typeof setTimeout> | undefined;
	let before: ReadonlySet<string> = new Set();
	const look = () => {
		if (!missed.has(lists)) timer ??= setTimeout(check, LIST_WAIT_MS);
	};
	const check = () => {
		timer = undefined;
		const missing = lists.missing(core.model);
		// While the room is out of reach, what is missing can still be on its way.
		const synced = core.collab.yjs?.session.synced === true;
		if (synced && [...missing].some((id) => before.has(id))) {
			missed.add(lists);
			reportLeftOut(core, [LIST_NOT_RECEIVED_MESSAGE]);
			return;
		}
		before = synced ? missing : new Set();
		if (missing.size) look();
	};
	return { look, stop: () => clearTimeout(timer) };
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
				if (lists.publish(core.model) || told.has(lists)) return;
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
			const missing = watchMissing(core, lists);
			publish();
			missing.look();
			return {
				update: (_view, previous) => {
					publish();
					if (view.state.doc !== previous.doc) missing.look();
				},
				destroy: () => {
					stop();
					missing.stop();
				},
			};
		},
	});
}
