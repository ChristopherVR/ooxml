// @vitest-environment jsdom
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { keyboardCaretPlugin } from './keyboard-caret';
import { schema } from './schema';

type Internals = { input: { lastFocus: number }; domObserver: { flush(): void } };
const views: EditorView[] = [];

function editor(withPlugin: boolean): EditorView {
	const doc = schema.node('doc', null, [
		schema.node('paragraph', null, [schema.text('Native body')]),
	]);
	const view = new EditorView(document.body.appendChild(document.createElement('div')), {
		state: EditorState.create({ doc, plugins: withPlugin ? [keyboardCaretPlugin()] : [] }),
		// No layout in jsdom.
		handleScrollToSelection: () => true,
	});
	views.push(view);
	return view;
}

/** Focuses `view` with the caret after "Nat", then moves the DOM caret to the document start as
 * the browser does for Home, and lets ProseMirror read it. */
function pressHomeRightAfterFocus(view: EditorView) {
	const text = view.dom.querySelector('p')!.firstChild!;
	const selection = document.getSelection()!;
	view.focus();
	selection.collapse(text, 3);
	(view as unknown as Internals).domObserver.flush();
	expect(view.state.selection.head).toBe(4);
	(view as unknown as Internals).input.lastFocus = Date.now();
	view.dom.dispatchEvent(new KeyboardEvent('keydown', { key: 'Home', bubbles: true }));
	selection.collapse(text, 0);
	(view as unknown as Internals).domObserver.flush();
}

afterEach(() => {
	for (const view of views.splice(0)) {
		view.dom.parentElement?.remove();
		view.destroy();
	}
});

describe('keyboardCaretPlugin', () => {
	it('keeps a keyboard move to the document start made right after the editor gains focus', () => {
		const view = editor(true);
		pressHomeRightAfterFocus(view);
		expect(view.state.selection.head).toBe(1);
	});

	it('guards against ProseMirror restoring the old caret without it', () => {
		// The behaviour the plugin exists for: ProseMirror takes the move for a browser reset.
		const view = editor(false);
		pressHomeRightAfterFocus(view);
		expect(view.state.selection.head).toBe(4);
	});
});
