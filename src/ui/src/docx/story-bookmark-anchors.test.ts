// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { anchorsCurrent, paragraphAnchors, type TextAnchor } from 'ooxml-core/docx/ui';
import {
	createDocument,
	type Block,
	type DocumentModel,
	type Paragraph,
	type TextRun,
} from 'ooxml-core/docx';
import { undo, redo } from 'prosemirror-history';
import type { EditorView } from 'prosemirror-view';
import { DocxEditorElement } from './index';
import './index';
import { withBlankHeaderFooter } from './header-footer-commands';
import { withMark, withoutMark } from './note-editor';

let editor: DocxEditorElement | undefined;
afterEach(() => {
	editor?.remove();
	editor = undefined;
});

const range = (name: string, from: number, to: number): TextAnchor[] => [
	{ name, edge: 'start', offset: from },
	{ name, edge: 'end', offset: to },
];
function paragraph(id: string, runs: TextRun[], anchors: TextAnchor[]): Paragraph {
	const bookmarks = anchors.filter(({ edge }) => edge === 'start').map(({ name }) => name);
	return {
		type: 'paragraph',
		id,
		runs,
		bookmarks,
		bookmarkAnchors: paragraphAnchors(runs, anchors),
	};
}
const STORIES = {
	header: '.dve-header [data-slot="default"]',
	note: 'li[data-docx-note-id="1"]',
} as const;
type Story = keyof typeof STORIES;

/** An editor whose header and footnote both hold `One two` with `two` bookmarked. */
function open(): { element: DocxEditorElement; body: EditorView } {
	const model = withBlankHeaderFooter(createDocument(), 'headers', () => 'h');
	model.sections![0]!.headers!.default!.blocks = [
		paragraph('hp', [{ text: 'One two' }], range('b', 4, 7)),
	];
	model.footnotes = [
		{
			id: '1',
			blocks: [
				paragraph(
					'np',
					[{ text: '', noteMark: 'footnote' }, { text: 'One two' }],
					range('b', 5, 8),
				),
			],
		},
	];
	editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editor.documentModel = model;
	return { element: editor, body: (editor as unknown as { view: EditorView }).view };
}
function openStory(element: DocxEditorElement, story: Story): EditorView {
	element
		.shadowRoot!.querySelector(STORIES[story])!
		.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
	return (
		element as unknown as { core: { parts: { activeView(): EditorView } } }
	).core.parts.activeView();
}
const blocksOf = (model: DocumentModel, story: Story): Block[] =>
	story === 'note' ? model.footnotes![0]!.blocks : model.sections![0]!.headers!.default!.blocks;

/** Each paragraph's text with the edges of its bookmarks; `~` when they are not exact. */
function shown(element: DocxEditorElement, story: Story): string[] {
	return (blocksOf(element.documentModel!, story) as Paragraph[]).map((item) => {
		let text = item.runs.map((run) => (run.noteMark ? '#' : run.text)).join('');
		const anchors = item.bookmarkAnchors?.anchors ?? [];
		for (const { edge, name, offset } of [...anchors].reverse())
			text = `${text.slice(0, offset)}${edge === 'start' ? `[${name} ` : ']'}${text.slice(offset)}`;
		return anchors.length && !anchorsCurrent(item.runs, item.bookmarkAnchors) ? `~${text}` : text;
	});
}

describe.each(['header', 'note'] as const)('bookmarks in the editor of a %s', (story) => {
	const mark = story === 'note' ? '#' : '';

	it('take in text typed at their start and not at their end', () => {
		const { element } = open();
		const view = openStory(element, story);
		view.dispatch(view.state.tr.insertText('t', 5));
		expect(shown(element, story)).toEqual([`${mark}One [b ttwo]`]);
		view.dispatch(view.state.tr.insertText('o', 9));
		expect(shown(element, story)).toEqual([`${mark}One [b ttwo]o`]);
	});

	it('span two paragraphs when one is split, and go with their text', () => {
		const { element } = open();
		const view = openStory(element, story);
		view.dispatch(view.state.tr.split(6));
		expect(shown(element, story)).toEqual([`${mark}One [b t`, 'wo]']);
		view.dispatch(view.state.tr.delete(5, view.state.doc.content.size - 1));
		expect(shown(element, story)).toEqual([`${mark}One `]);
		expect((blocksOf(element.documentModel!, story)[0] as Paragraph).bookmarks ?? []).toEqual([]);
	});

	it('come back where they were on undo, and on redo', () => {
		const { element, body } = open();
		const view = openStory(element, story);
		view.dispatch(view.state.tr.delete(5, 8));
		const target = story === 'header' ? body : view;
		undo(target.state, target.dispatch);
		expect(shown(element, story)).toEqual([`${mark}One [b two]`]);
		// What is typed after an undo still moves them.
		view.dispatch(view.state.tr.insertText('X', 1));
		expect(shown(element, story)).toEqual([`${mark}XOne [b two]`]);
		undo(target.state, target.dispatch);
		redo(target.state, target.dispatch);
		expect(shown(element, story)).toEqual([`${mark}XOne [b two]`]);
	});
});

describe('the number mark of a note', () => {
	const MARK: TextRun = { text: '', noteMark: 'footnote' };

	it('leaves bookmarks before and after it where they were', () => {
		const anchors = [
			...range('all', 0, 4),
			...range('text', 1, 4),
			{ name: 'between', edge: 'start' as const, offset: 0, block: true as const },
		];
		const blocks = [paragraph('p', [MARK, { text: 'abc' }], anchors)];
		const { editable, mark } = withoutMark(blocks);
		const [first] = editable as Paragraph[];
		expect(anchorsCurrent(first!.runs, first!.bookmarkAnchors)).toBe(true);
		expect(withMark(editable, mark)).toEqual(blocks);
	});

	it('does not make anchors exact that were not', () => {
		const item = paragraph('p', [MARK, { text: 'abc' }], range('b', 1, 2));
		const stale = { ...item, runs: [MARK, { text: 'changed' }] };
		const { editable, mark } = withoutMark([stale]);
		const [back] = withMark(editable, mark) as Paragraph[];
		expect(anchorsCurrent(back!.runs, back!.bookmarkAnchors)).toBe(false);
	});
});
