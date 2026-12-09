// A caret the user moves with the keyboard stays where they moved it. ProseMirror (1.44 and later)
// treats a DOM selection that collapses at the very start of the document within 200 ms of the
// editor gaining focus as the browser resetting the selection, and puts the old selection back,
// even after a click (1.43 exempted recent clicks). So Home, Ctrl+Home or an arrow key pressed
// right after a click or after a dialog hands focus back to the editor was undone whenever it
// reached the first paragraph's start: the caret stayed put and the next typing landed elsewhere.
// A key pressed in the editor is the user's own input, so it ends that just-focused window.
import { Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';

interface FocusInput {
	lastFocus?: number;
}

/** Ends ProseMirror's just-focused window, so the selection change this key causes is kept. */
export function keepKeyboardCaret(view: EditorView): boolean {
	const input = (view as unknown as { input?: FocusInput }).input;
	if (input?.lastFocus) input.lastFocus = 0;
	return false;
}

/** Keeps every editor's keyboard caret moves after focus (see `keepKeyboardCaret`). */
export const keyboardCaretPlugin = () =>
	new Plugin({ props: { handleDOMEvents: { keydown: keepKeyboardCaret } } });
