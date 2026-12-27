// What the editor of a footnote or endnote is told apart by. Its drawings stay in line with the text,
// as Word lays them out: one that is pasted or dropped there floating goes in line.
import { Plugin, PluginKey, type EditorState } from 'prosemirror-state';
import type { LocalizationKey } from './localization';
import { parsePlacement } from './print-float-locate';

const noteStory = new PluginKey<boolean>('dve-note-story');

export const NOTE_WRAP_REASON: LocalizationKey =
	'Drawings in footnotes and endnotes stay in line with the text.';

export function noteStoryPlugin(): Plugin {
	return new Plugin({
		key: noteStory,
		state: { init: () => true, apply: () => true },
		appendTransaction(transactions, _old, state) {
			if (!transactions.some((transaction) => transaction.docChanged)) return null;
			const { tr } = state;
			state.doc.descendants((node, pos) => {
				if (!node.attrs.anchored || node.attrs.vmlFloat) return;
				const room = parsePlacement(node.attrs.placement)?.effectExtentPx;
				tr.setNodeAttribute(pos, 'anchored', false)
					.setNodeAttribute(pos, 'placement', null)
					.setNodeAttribute(pos, 'inlineEffectExtentPx', room ? JSON.stringify(room) : null);
			});
			return tr.docChanged ? tr : null;
		},
	});
}

/** Whether `state` is that of a footnote's or endnote's own editor. */
export function isNoteStory(state: EditorState): boolean {
	return noteStory.getState(state) === true;
}
