// @vitest-environment jsdom
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { schema } from './schema';

const views: EditorView[] = [];

function editor(): EditorView {
	const doc = schema.node('doc', null, [schema.node('paragraph', null, [schema.text('zq body ')])]);
	const view = new EditorView(document.body.appendChild(document.createElement('div')), {
		state: EditorState.create({ doc }),
		handleScrollToSelection: () => true,
	});
	// jsdom has no layout. Hit the middle of the word "body" on every press.
	view.posAtCoords = () => ({ pos: 5, inside: 0, affinity: 0 });
	views.push(view);
	return view;
}

function press(view: EditorView, detail: number): void {
	for (const type of ['mousedown', 'mouseup'])
		view.dom.dispatchEvent(
			new MouseEvent(type, { bubbles: true, cancelable: true, clientX: 2, clientY: 4, detail }),
		);
}

afterEach(() => {
	for (const view of views.splice(0)) {
		view.dom.parentElement?.remove();
		view.destroy();
	}
});

describe('browser click counts in the Word editor', () => {
	it('keeps two separate clicks at one place single clicks, as the browser counts them', () => {
		// Clicking into the body, Find walking the stories, then clicking the same place again
		// within ProseMirror's 500 ms selected the space under the pointer as a double click would.
		const view = editor();
		press(view, 1);
		press(view, 1);
		expect(view.state.selection).toMatchObject({ from: 5, to: 5 });
	});

	it('still takes the browser double and triple clicks', () => {
		const view = editor();
		press(view, 1);
		press(view, 2);
		expect(view.state.selection).toMatchObject({ from: 4, to: 8 });
		press(view, 3);
		expect(view.state.selection).toMatchObject({ from: 1, to: 9 });
	});
});
