// The document the cross-story Find tests search: a body with two text boxes (one Word wrote in a
// form this editor cannot rewrite), a header part shared by two sections with a text box of its
// own, a first-page footer, two footnotes, an endnote and two comments by different reviewers,
// each with "zq" in it. The editor's model follows its document, as in the editor.
import { vi } from 'vitest';
import { history } from 'prosemirror-history';
import { EditorState } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import {
	createDocument,
	sectionsOf,
	type Block,
	type DocumentModel,
	type HeaderFooterContent,
	type SectionProperties,
	type TextRun,
} from 'ooxml-core/docx';
import { SearchController, type SearchStoryHost } from '../search-controller';
import { docToModel, modelToDoc } from '../model-adapter';

export const para = (id: string, text: string, mark?: 'footnote' | 'endnote'): Block => ({
	type: 'paragraph',
	id,
	runs: [...(mark ? [{ text: '1', noteMark: mark }] : []), { text }],
});
export const box = (lines: string[], editable = true): TextRun => ({
	text: '',
	image: {
		relId: '',
		partName: '',
		contentType: '',
		widthPx: 160,
		heightPx: 48,
		unsupported: 'Text box',
		textBoxText: lines,
		textBoxEditable: editable,
		textBoxBorder: true,
	},
});
export const part = (text: string, partName?: string, runs: TextRun[] = []): HeaderFooterContent => ({
	blocks: [{ type: 'paragraph', id: `h-${text}`, runs: [{ text }, ...runs] }],
	...(partName ? { partName } : {}),
});
export const section = (extra: Partial<SectionProperties>): SectionProperties =>
	({ ...sectionsOf(createDocument())[0]!, ...extra });

export function startModel(): DocumentModel {
	const shared = part('zq header', 'word/header1.xml', [{ text: ' ' }, box(['zq header box'])]);
	return {
		...createDocument(),
		blocks: [
			{ type: 'paragraph', id: 'body', runs: [{ text: 'zq body ' }, box(['zq box'])] },
			{ type: 'paragraph', id: 'locked', runs: [box(['zq locked'], false)] },
		],
		footnotes: [
			{ id: '1', blocks: [para('f1', ' zq note one', 'footnote')] },
			{ id: '2', blocks: [para('f2', ' zq note two', 'footnote')] },
		],
		endnotes: [{ id: '3', blocks: [para('e1', ' zq end', 'endnote')] }],
		comments: [
			{ id: '10', author: 'Me', text: 'zq mine\nsecond line' },
			{ id: '11', author: 'Someone else', text: 'zq theirs' },
		],
		sections: [
			section({
				endsAtBlockId: 'body',
				headers: { default: shared },
				footers: { first: part('zq footer') },
			}),
			section({ endsAtBlockId: 'locked', headers: { default: { ...shared } } }),
		],
	};
}

export function fixture(options: { canEdit?: boolean; editable?: boolean; comments?: boolean } = {}) {
	const base = startModel();
	const element = document.createElement('div');
	document.body.append(element);
	const view: EditorView = new EditorView(element, {
		state: EditorState.create({ doc: modelToDoc(base), plugins: [history()] }),
		editable: () => options.editable ?? true,
		dispatchTransaction(transaction) {
			view.updateState(view.state.apply(transaction));
		},
	});
	// The editor's model follows its document, whose attributes hold every story.
	const model = () => docToModel(view.state.doc, base);
	let open: { key: string; view: EditorView } | undefined;
	const shown: string[] = [];
	const host: SearchStoryHost = {
		model,
		openStory: () => open,
		showStory: vi.fn((story) => shown.push(story.kind)),
		closeStory: vi.fn(() => {
			open = undefined;
		}),
		canEditStories: () => options.canEdit ?? true,
		showComment: vi.fn(),
		commentAuthor: () => (options.comments === false ? undefined : 'Me'),
	};
	const search = new SearchController(() => view, host);
	return {
		view,
		host,
		search,
		shown,
		model,
		openStory: (key: string, blocks: Block[]) => {
			const storyHost = document.createElement('div');
			document.body.append(storyHost);
			const storyView: EditorView = new EditorView(storyHost, {
				state: EditorState.create({
					doc: modelToDoc({ ...createDocument(), blocks }),
					plugins: [history()],
				}),
				dispatchTransaction(transaction) {
					storyView.updateState(storyView.state.apply(transaction));
				},
			});
			open = { key, view: storyView };
			return storyView;
		},
	};
}

export const text = (blocks: readonly Block[] | undefined) =>
	(blocks ?? [])
		.flatMap((block) =>
			block.type === 'paragraph'
				? block.runs.map((run) => run.text || run.image?.textBoxText?.join('|') || '')
				: [],
		)
		.join('');
export const boxes = (view: EditorView) => {
	const found: unknown[] = [];
	view.state.doc.descendants((node) => {
		if (node.attrs.textBoxText) found.push(JSON.parse(node.attrs.textBoxText));
	});
	return found;
};
