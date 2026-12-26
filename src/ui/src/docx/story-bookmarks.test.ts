// @vitest-environment jsdom
// Insert > Bookmark and Go To over the whole document: the body, a header, a note and text boxes.
import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import {
	createDocument,
	type Block,
	type DocumentModel,
	type InlineImage,
	type Paragraph,
	type ShapeSpec,
	type TextRun,
} from 'ooxml-core/docx';
import { anchorsCurrent, paragraphAnchors, type TextAnchor } from 'ooxml-core/docx/ui';
import { undo } from 'prosemirror-history';
import { NodeSelection, TextSelection } from 'prosemirror-state';
import { DocxEditorElement } from './index';
import './index';
import type { EditorCore } from './editor-core';
import { openGoToPanel } from './go-to-panel';
import { withBlankHeaderFooter } from './header-footer-commands';
import { createBookmarkDialog } from './bookmark-dialog';
import { bookmarkStories } from './story-bookmarks';

// ProseMirror asks where the selection is with execCommand, which jsdom does not have, as it takes
// jsdom for Safari. Scrolling to it asks a range for its rectangles, which jsdom has no layout for.
const NO_LAYOUT = {
	getClientRects: () => ({ length: 0 }),
	getBoundingClientRect: () => ({ top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0 }),
};
const rangeBefore = Object.keys(NO_LAYOUT).map(
	(name) => [name, Object.getOwnPropertyDescriptor(Range.prototype, name)] as const,
);
beforeAll(() => {
	Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
	for (const [name, value] of Object.entries(NO_LAYOUT))
		Object.defineProperty(Range.prototype, name, { configurable: true, writable: true, value });
});
afterAll(() => {
	Reflect.deleteProperty(document, 'execCommand');
	for (const [name, before] of rangeBefore)
		if (before) Object.defineProperty(Range.prototype, name, before);
		else Reflect.deleteProperty(Range.prototype, name);
});

let editor: DocxEditorElement | undefined;
afterEach(() => {
	editor?.remove();
	editor = undefined;
	document.body.replaceChildren();
});

/** `text` with the word `name` in it bookmarked under that name. */
function marked(id: string, text: string, name: string, before: TextRun[] = []): Paragraph {
	const runs = [...before, { text }];
	const from = before.length + text.indexOf(name);
	const anchors: TextAnchor[] = [
		{ name, edge: 'start', offset: from },
		{ name, edge: 'end', offset: from + name.length },
	];
	return {
		type: 'paragraph',
		id,
		runs,
		bookmarks: [name],
		bookmarkAnchors: paragraphAnchors(runs, anchors),
	};
}
const box = (blocks: Block[]): TextRun => ({
	text: '',
	image: {
		relId: '',
		partName: '',
		contentType: 'application/octet-stream',
		widthPx: 200,
		heightPx: 100,
		unsupported: 'Text box',
		shape: { preset: 'rect', editable: false, textEditable: false },
		textBoxText: ['In boxed text'],
		textBoxContent: { blocks },
	} as InlineImage,
});

const group = (groupChildren: NonNullable<ShapeSpec['groupChildren']>): TextRun => ({
	text: '',
	image: {
		relId: '',
		partName: '',
		contentType: 'application/octet-stream',
		widthPx: 200,
		heightPx: 100,
		unsupported: 'Drawing object',
		shape: {
			preset: 'rect',
			editable: false,
			textEditable: false,
			groupExtent: { xPx: 0, yPx: 0, widthPx: 200, heightPx: 100 },
			groupChildren,
		},
	} as InlineImage,
});

function open(): EditorCore {
	const model = withBlankHeaderFooter(createDocument(), 'headers', () => 'h');
	model.blocks = [
		marked('b1', 'Some main text', 'main'),
		{
			type: 'paragraph',
			id: 'b2',
			runs: [{ text: 'Box ' }, box([marked('x1', 'In boxed text', 'boxed')])],
		},
	];
	model.sections![0]!.headers!.default!.blocks = [marked('h1', 'The heading here', 'heading')];
	model.footnotes = [
		{
			id: '1',
			blocks: [marked('n1', 'A noted thing', 'noted', [{ text: '', noteMark: 'footnote' }])],
		},
	];
	editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editor.documentModel = model;
	return (editor as unknown as { core: EditorCore }).core;
}
const headerOf = (model: DocumentModel) =>
	model.sections![0]!.headers!.default!.blocks[0] as Paragraph;
const boxOf = (model: DocumentModel) =>
	(model.blocks[1] as Paragraph).runs.find((run) => run.image)!.image!.textBoxContent!
		.blocks[0] as Paragraph;
const selected = (core: EditorCore) => {
	const { state } = core.parts.activeView() ?? core.view!;
	return state.doc.textBetween(state.selection.from, state.selection.to);
};

describe('the bookmarks of every story', () => {
	it('are listed by story, or by name', () => {
		const stories = bookmarkStories(open());
		expect(stories.list()).toEqual(['main', 'boxed', 'heading', 'noted']);
		expect(stories.list({ order: 'name' })).toEqual(['boxed', 'heading', 'main', 'noted']);
	});

	it('are gone to where they are', () => {
		const core = open();
		const stories = bookmarkStories(core);
		for (const name of ['heading', 'noted', 'boxed']) {
			expect(stories.goTo(name)).toBe(true);
			expect(core.parts.activeView()).toBeDefined();
			expect(selected(core)).toBe(name);
		}
		expect(stories.goTo('main')).toBe(true);
		expect(core.parts.activeView()).toBeUndefined();
		expect(selected(core)).toBe('main');
		expect(stories.goTo('nowhere')).toBe(false);
	});

	it('are deleted from the story that has them, as one undo step each', () => {
		const core = open();
		const stories = bookmarkStories(core);
		for (const name of ['heading', 'noted', 'boxed', 'main'])
			expect(stories.remove(name)).toBe(true);
		expect(stories.list()).toEqual([]);
		expect(headerOf(core.model).runs[0]!.text).toBe('The heading here');
		// The empty list is what makes a save take the markers out.
		expect(headerOf(core.model).bookmarkAnchors?.anchors).toEqual([]);
		expect(boxOf(core.model).bookmarkAnchors?.anchors).toEqual([]);
		undo(core.view!.state, core.view!.dispatch);
		expect(stories.list()).toEqual(['main']);
		undo(core.view!.state, core.view!.dispatch);
		expect(stories.list()).toEqual(['main', 'boxed']);
	});

	it('move to the body when their name is added there, whatever its case', () => {
		const core = open();
		const stories = bookmarkStories(core);
		const { state } = core.view!;
		core.view!.dispatch(state.tr.setSelection(TextSelection.create(state.doc, 1, 5)));
		expect(stories.add('HEADING')).toBe('moved');
		expect(stories.list()).toEqual(['HEADING', 'main', 'boxed', 'noted']);
		undo(core.view!.state, core.view!.dispatch);
		expect(stories.list()).toEqual(['main', 'boxed', 'heading', 'noted']);
		expect(stories.add('Fresh')).toBe('added');
		expect(stories.add('two words')).toBe('characters');
	});

	it('move to an open header from the body', () => {
		const core = open();
		const stories = bookmarkStories(core);
		stories.goTo('heading');
		expect(stories.add('main')).toBe('moved');
		expect(headerOf(core.model).bookmarks).toEqual(['heading', 'main']);
		expect((core.model.blocks[0] as Paragraph).bookmarks ?? []).toEqual([]);
	});

	it('move with the text typed in a text box', () => {
		const core = open();
		bookmarkStories(core).goTo('boxed');
		const inner = core.parts.activeView()!;
		inner.dispatch(inner.state.tr.insertText('XX', 1));
		const paragraph = boxOf(core.model);
		expect(paragraph.runs[0]!.text).toBe('XXIn boxed text');
		expect(paragraph.bookmarkAnchors?.anchors.map(({ offset }) => offset)).toEqual([5, 10]);
		expect(anchorsCurrent(paragraph.runs, paragraph.bookmarkAnchors)).toBe(true);
	});

	it('leave a text box that cannot be edited in place selected', () => {
		const core = open();
		const { view } = core;
		view!.setProps({ editable: () => false });
		expect(bookmarkStories(core).goTo('boxed')).toBe(true);
		expect(view!.state.selection).toBeInstanceOf(NodeSelection);
		expect(bookmarkStories(core).remove('boxed')).toBe(false);
	});

	it('lists, jumps to and removes bookmarks inside nested text boxes and group shapes', () => {
		const core = open();
		const nestedBox = box([marked('nb1', 'In nestedBox here', 'nestedBox')]);
		const groupBox = group([
			{
				xPx: 0,
				yPx: 0,
				widthPx: 100,
				heightPx: 50,
				shape: { preset: 'rect', editable: false, textEditable: false },
				textBoxContent: { blocks: [marked('gb1', 'In groupBox here', 'groupBox')] },
			},
			{
				xPx: 0,
				yPx: 50,
				widthPx: 100,
				heightPx: 50,
				shape: {
					preset: 'rect',
					editable: false,
					textEditable: false,
					groupExtent: { xPx: 0, yPx: 0, widthPx: 100, heightPx: 50 },
					groupChildren: [
						{
							xPx: 0,
							yPx: 0,
							widthPx: 100,
							heightPx: 50,
							shape: { preset: 'rect', editable: false, textEditable: false },
							textBoxContent: { blocks: [marked('ng1', 'In deepGroup here', 'deepGroup')] },
						},
					],
				},
			},
		]);
		const [first] = core.model.blocks as Paragraph[];
		editor!.documentModel = {
			...core.model,
			blocks: [
				first!,
				{
					type: 'paragraph',
					id: 'b2',
					runs: [
						{ text: 'Outer ' },
						box([
							marked('x1', 'In boxed text ', 'boxed'),
							{ type: 'paragraph', id: 'x2', runs: [nestedBox] },
						]),
						groupBox,
					],
				},
			],
		};
		const stories = bookmarkStories(core);
		expect(stories.list()).toEqual([
			'main',
			'boxed',
			'nestedBox',
			'groupBox',
			'deepGroup',
			'heading',
			'noted',
		]);

		expect(stories.goTo('groupBox')).toBe(true);
		expect(core.view!.state.selection).toBeInstanceOf(NodeSelection);

		expect(stories.goTo('nestedBox')).toBe(true);
		expect(core.parts.activeView()).toBeDefined();

		expect(stories.remove('nestedBox')).toBe(true);
		expect(stories.remove('deepGroup')).toBe(true);
		expect(stories.list()).toEqual(['main', 'boxed', 'groupBox', 'heading', 'noted']);
	});
});

describe('the lists that show them', () => {
	it('the Bookmark dialog', () => {
		const core = open();
		const dialog = createBookmarkDialog(() => core.targetView(), bookmarkStories(core));
		document.body.append(dialog.element);
		dialog.open();
		const list = dialog.element.querySelector('select')!;
		expect([...list.options].map(({ value }) => value)).toEqual([
			'boxed',
			'heading',
			'main',
			'noted',
		]);
	});

	it('Go To', () => {
		const core = open();
		const anchor = document.createElement('button');
		document.body.append(anchor);
		const closed = vi.fn();
		openGoToPanel(anchor, core.view!, core.model, closed, bookmarkStories(core));
		const panel = document.querySelector('.go-to-panel')!;
		const kind = panel.querySelector('select')!;
		kind.value = 'bookmark';
		kind.dispatchEvent(new Event('change'));
		const items = [...panel.querySelectorAll<HTMLButtonElement>('[role="option"]')];
		expect(items.map((item) => item.textContent)).toEqual(['main', 'boxed', 'heading', 'noted']);
		items[2]!.click();
		expect(closed).toHaveBeenCalledOnce();
		expect(selected(core)).toBe('heading');
	});
});
