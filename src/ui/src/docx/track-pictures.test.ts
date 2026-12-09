// @vitest-environment jsdom
import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import { createDocument, sectionsOf, type TextRun } from 'ooxml-core/docx';
import { collectRevisionRanges } from 'ooxml-core/docx/ui';
import { NodeSelection, TextSelection } from 'prosemirror-state';
import type { Node } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { closeHistory } from 'prosemirror-history';
import { DocxEditorElement, registerDocxEditor } from './index';
import { acceptAllChanges, rejectAllChanges } from './review-commands';

registerDocxEditor();
beforeAll(() => {
	Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
	Object.assign(Range.prototype, {
		getClientRects: () => [],
		getBoundingClientRect: () => ({ top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0 }),
	});
});
afterEach(() => document.body.replaceChildren());

const picture: TextRun = {
	text: '',
	image: {
		relId: 'r1',
		partName: '/word/media/a.png',
		contentType: 'image/png',
		widthPx: 10,
		heightPx: 10,
	},
};
function mount() {
	const model = createDocument();
	model.trackChanges = true;
	model.blocks = [
		{ type: 'paragraph', id: 'first', runs: [{ text: 'Hello' }, picture, { text: ' world' }] },
	];
	model.sections = sectionsOf(model);
	const element = document.createElement('docx-editor') as DocxEditorElement;
	element.documentModel = model;
	document.body.append(element);
	return { element, view: (element as unknown as { view: EditorView }).view };
}
const kinds = (view: EditorView) =>
	collectRevisionRanges(view.state.doc).map((range) => range.kind);
const pictures = (doc: Node) => {
	const positions: number[] = [];
	doc.descendants((node, pos) => {
		if (node.type.name === 'image') positions.push(pos);
	});
	return positions;
};
function resolve(view: EditorView, mode: 'accept' | 'reject') {
	view.dispatch(closeHistory(view.state.tr));
	expect((mode === 'accept' ? acceptAllChanges : rejectAllChanges)(view)).toBe(true);
	expect(collectRevisionRanges(view.state.doc)).toEqual([]);
}
/** What ProseMirror dispatches when a picture is dragged to the end of the paragraph. */
function drag(view: EditorView) {
	const image = view.state.doc.nodeAt(6)!;
	const tr = view.state.tr.setSelection(NodeSelection.create(view.state.doc, 6)).deleteSelection();
	tr.insert(tr.doc.content.size - 1, image).setMeta('uiEvent', 'drop');
	view.dispatch(tr);
}

describe('tracked pictures', () => {
	for (const mode of ['accept', 'reject'] as const)
		it(`records a dragged picture as deleted and inserted (${mode})`, () => {
			const { element, view } = mount();
			const original = view.state.doc;
			drag(view);
			expect(kinds(view)).toEqual(['delete', 'insert']);
			const runs = (element.documentModel!.blocks[0] as { runs: TextRun[] }).runs;
			expect(runs.filter((run) => run.image).map((run) => run.revision?.kind)).toEqual([
				'delete',
				'insert',
			]);
			resolve(view, mode);
			if (mode === 'reject') expect(view.state.doc.eq(original)).toBe(true);
			else {
				expect(pictures(view.state.doc)).toEqual([view.state.doc.content.size - 2]);
				expect(view.state.doc.textContent).toBe('Hello world');
			}
		});

	it('records an inserted picture and removes it on reject', () => {
		const { view } = mount();
		const original = view.state.doc;
		const image = view.state.doc.nodeAt(6)!;
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 2)));
		view.dispatch(view.state.tr.replaceSelectionWith(image.type.create(image.attrs), false));
		expect(kinds(view)).toEqual(['insert']);
		resolve(view, 'reject');
		expect(view.state.doc.eq(original)).toBe(true);
	});
});
