// @vitest-environment jsdom
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { bookmarkAnchorsPlugin } from './bookmark-anchors';
import { addBookmark } from './bookmark-commands';
import { bookmarkMarksPlugin } from './bookmark-marks-view';
import { schema } from './schema';

afterEach(() => (document.body.innerHTML = ''));

function editor(text: string) {
	const doc = schema.node('doc', null, [
		schema.nodes.paragraph!.create({ id: 'p0' }, schema.text(text)),
	]);
	const host = document.createElement('div');
	document.body.append(host);
	return new EditorView(host, {
		state: EditorState.create({ doc, plugins: [bookmarkAnchorsPlugin(), bookmarkMarksPlugin()] }),
	});
}
const select = (view: EditorView, from: number, to = from) =>
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to)));
/** The paragraph's text with each mark as `[`, `]` or `|`. */
const shown = (view: EditorView) =>
	[...view.dom.querySelector('p')!.childNodes]
		.map((node) =>
			node instanceof HTMLElement && node.classList.contains('dve-bookmark-mark')
				? { start: '[', end: ']', point: '|' }[
						node.classList.contains('dve-bookmark-start')
							? 'start'
							: node.classList.contains('dve-bookmark-end')
								? 'end'
								: 'point'
					]
				: node.textContent,
		)
		.join('');

describe('Show bookmarks', () => {
	it('brackets each bookmark, an empty one as an I-beam, and skips hidden ones', () => {
		const view = editor('Hello world here');
		select(view, 7, 12);
		addBookmark(view, 'Place');
		select(view, 1);
		addBookmark(view, 'Caret');
		expect(shown(view)).toBe('|Hello [world] here');
		view.dispatch(view.state.tr.insertText('big ', 7));
		expect(shown(view)).toBe('|Hello [big world] here');
		view.destroy();
	});

	it('draws no mark for a hidden bookmark', () => {
		const view = editor('Hello');
		select(view, 1, 6);
		const tr = view.state.tr;
		view.dispatch(
			tr.setNodeAttribute(0, 'bookmarkAnchors', [
				{ name: '_Toc1', edge: 'start', offset: 0 },
				{ name: '_Toc1', edge: 'end', offset: 5 },
			]),
		);
		expect(view.dom.querySelectorAll('.dve-bookmark-mark')).toHaveLength(0);
		view.destroy();
	});
});
