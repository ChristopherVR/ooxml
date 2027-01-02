// The editors of a footnote, an endnote and a text box take no shape, group, canvas or ink: Word opens
// no file with one there that has text in it, and does not save a file with any other. A paste leaves
// them out (`drawing-paste.ts`); what comes in any other way (a drop, Insert > Text Box) is refused
// here. What the file has there already stays, and can be moved and edited.
import { inlineNodeRun, isDrawingObject } from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import { Plugin, PluginKey, type EditorState } from 'prosemirror-state';
import { translate, type EditorLocale } from './localization';
import { REMOTE_TRANSACTION_META } from './track-changes-mode';

const storyDrawings = new PluginKey<true>('dve-story-drawings');

/** Whether `state` is that of an editor that takes no drawing object. */
export const refusesDrawingObjects = (state: EditorState): boolean =>
	storyDrawings.getState(state) === true;

function objectsIn(doc: Node): number {
	let count = 0;
	doc.descendants((node) => {
		const image = node.type.name === 'image' && inlineNodeRun(node)?.image;
		if (image && isDrawingObject(image)) count += 1;
	});
	return count;
}

export function storyDrawingsPlugin(host: {
	locale(): EditorLocale;
	reportError(error: Error): void;
}): Plugin {
	let told = false;
	return new Plugin({
		key: storyDrawings,
		state: { init: () => true as const, apply: () => true as const },
		filterTransaction: (tr) => {
			// Undo brings back what was there, and other plugins only complete a change.
			if (
				!tr.docChanged ||
				tr.getMeta(REMOTE_TRANSACTION_META) ||
				tr.getMeta('history$') ||
				tr.getMeta('appendedTransaction')
			)
				return true;
			if (objectsIn(tr.doc) <= objectsIn(tr.before)) return true;
			// A command may try what it is about to do first.
			if (!told)
				host.reportError(
					new Error(
						translate(
							host.locale(),
							'A drawing could not be pasted: this editor cannot make a complete copy of it.',
						),
					),
				);
			told = true;
			queueMicrotask(() => (told = false));
			return false;
		},
	});
}
