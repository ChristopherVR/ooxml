// @vitest-environment jsdom
import type { DocumentModel, Paragraph } from 'ooxml-core/docx';
import type { ImportedContent } from 'ooxml-core/docx/layout';
import { Slice } from 'prosemirror-model';
import { EditorState, Plugin } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import type { EditorCore } from './editor-core';
import { ImageMediaCache } from './image-media';
import { copiedImportedContent, importedContentPlugin } from './imported-content-view';
import { docToModel, modelToDoc } from './model-adapter';

afterEach(() => (document.body.innerHTML = ''));

const paragraph = (id: string, text: string): Paragraph => ({
	type: 'paragraph',
	id,
	runs: [{ text }],
});
const content = (before: string, text: string): ImportedContent => ({
	partName: 'word/chunk.html',
	before,
	index: Number(before.slice(1)),
	blocks: [paragraph('altChunk1-p0', text)],
	paragraphStyles: {},
	characterStyles: {},
	tableStyles: {},
});
const model = (importedContent?: ImportedContent[]): DocumentModel => ({
	blocks: [paragraph('p0', 'one'), paragraph('p1', 'two')],
	page: {
		width: 816,
		height: 1056,
		marginTop: 96,
		marginRight: 96,
		marginBottom: 96,
		marginLeft: 96,
	},
	warnings: [],
	...(importedContent && { importedContent }),
});

function editor(source: DocumentModel): EditorView {
	const core = {
		model: source,
		locale: 'en',
		imageMedia: new ImageMediaCache(() => undefined),
		inserts: { pictureCopy: () => new Plugin({}) },
	} as unknown as EditorCore;
	const host = document.createElement('div');
	document.body.append(host);
	return new EditorView(host, {
		state: EditorState.create({ doc: modelToDoc(source), plugins: [importedContentPlugin(core)] }),
	});
}
const shown = (view: EditorView) =>
	[...view.dom.children].map((element) =>
		element.classList.contains('dve-imported-content')
			? `[${element.textContent}]`
			: element.textContent,
	);

describe('imported content on the editing surface', () => {
	it('copies text without the ids, lists, styles and notes only the view has', () => {
		const source = model();
		const copiedFrom = modelToDoc({
			...source,
			blocks: [
				{
					...paragraph('altChunk1-p0', 'item'),
					style: 'altChunk1-Big',
					numbering: { numId: 1_000_000_000, level: 0 },
					runs: [
						{ text: 'item', style: 'altChunk1-Strong' },
						{ text: '', noteReference: { kind: 'footnote', id: 'altChunk1-2' } },
					],
				},
			],
		});
		const { content: copied } = copiedImportedContent(new Slice(copiedFrom.content, 1, 1), source);
		expect(copied.firstChild!.attrs).toMatchObject({ id: '', style: '', numId: null, ilvl: null });
		expect(copied.firstChild!.textContent).toBe('item');
		expect(copied.firstChild!.childCount).toBe(1);
		expect(copied.firstChild!.firstChild!.marks.map((mark) => mark.type.name)).not.toContain(
			'characterStyle',
		);
	});

	it('leaves the content of a header or a text box out of the body', () => {
		const view = editor(
			model([
				{ ...content('p1', 'top'), story: 'word/header1.xml' },
				{ ...content('box-p0', 'boxed'), inBox: true },
			]),
		);
		expect(shown(view)).toEqual(['one', 'two']);
		view.destroy();
	});

	it('is drawn in place, named and read only, and is not part of the document', () => {
		const source = model([content('p1', 'imported')]);
		const view = editor(source);
		expect(shown(view)).toEqual(['one', '[imported]', 'two']);
		const element = view.dom.querySelector<HTMLElement>('.dve-imported-content')!;
		expect(element.contentEditable).toBe('false');
		expect(element.getAttribute('aria-label')).toBe('Imported content (read-only)');
		expect(element.querySelector('.ProseMirror')!.getAttribute('contenteditable')).toBe('false');
		expect(view.state.doc.textContent).toBe('onetwo');
		const saved = docToModel(view.state.doc, source);
		expect(saved.blocks.map((block) => block.id)).toEqual(['p0', 'p1']);
		expect(saved.importedContent).toBe(source.importedContent);
		view.destroy();
	});

	it('keeps its place and its element while the text around it changes', () => {
		const view = editor(model([content('p1', 'imported')]));
		const element = view.dom.querySelector('.dve-imported-content');
		view.dispatch(view.state.tr.insertText('X', 1));
		expect(shown(view)).toEqual(['Xone', '[imported]', 'two']);
		expect(view.dom.querySelector('.dve-imported-content')).toBe(element);
		// The paragraph it stood before is deleted.
		const second = view.state.doc.child(0).nodeSize;
		view.dispatch(view.state.tr.delete(second, view.state.doc.content.size));
		expect(shown(view)).toEqual(['Xone', '[imported]']);
		view.destroy();
	});

	it('draws nothing for a document without any', () => {
		const view = editor(model());
		expect(view.dom.querySelector('.dve-imported-content')).toBeNull();
		view.destroy();
	});

	it('leaves the comment marks of a chunk out, whose comments the pane does not list', () => {
		const chunk = content('p1', 'noted');
		(chunk.blocks[0] as Paragraph).runs = [{ text: 'noted', commentIds: ['altChunk1-0'] }];
		chunk.comments = [{ id: 'altChunk1-0', author: 'Ada', text: 'Look' }];
		const source = model([chunk]);
		const view = editor(source);
		expect(shown(view)).toEqual(['one', '[noted]', 'two']);
		expect(view.dom.querySelector('[data-comment-ids]')).toBeNull();
		view.destroy();
	});
});
