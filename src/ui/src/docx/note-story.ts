// What the editor of a footnote or endnote is told apart by. Its drawings stay in line with the text:
// the note area of a page draws no floating ones, so a picture that starts floating there would be
// saved but no longer shown.
import { Plugin, PluginKey, type EditorState } from 'prosemirror-state';
import type { LocalizationKey } from './localization';

const noteStory = new PluginKey<boolean>('dve-note-story');

export const NOTE_WRAP_REASON: LocalizationKey =
	'Drawings in footnotes and endnotes stay in line with the text.';

export function noteStoryPlugin(): Plugin {
	return new Plugin({ key: noteStory, state: { init: () => true, apply: () => true } });
}

/** Whether `state` is that of a footnote's or endnote's own editor. */
export function isNoteStory(state: EditorState): boolean {
	return noteStory.getState(state) === true;
}
