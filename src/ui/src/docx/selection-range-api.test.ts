// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { createDocument, loadDocx, type DocumentModel, type Paragraph } from 'ooxml-core/docx';
import { insertDocxField, splitDocxRun } from 'ooxml-core/automation';
import type { DocxSelectionRange } from 'ooxml-core/docx/ui';
import { registerDocxEditor, type DocxEditorElement } from './index';

registerDocxEditor();

const viewOf = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;
const paragraph = (id: string, text: string): Paragraph => ({
	type: 'paragraph',
	id,
	runs: [{ text }],
});

/** `Intro`, `Hello world`, then a one-cell table holding `Cell text`, under ids the editor made. */
function mount() {
	const model: DocumentModel = createDocument();
	model.blocks = [
		paragraph('intro', 'Intro'),
		paragraph('hello', 'Hello world'),
		{ type: 'table', id: 'grid', rows: [[{ paragraphs: [paragraph('cell', 'Cell text')] }]] },
	];
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = model;
	document.body.append(editor);
	return editor;
}

/** Selects `length` characters from character `index` of the first text holding `text`. */
function select(editor: DocxEditorElement, text: string, index: number, length = 0) {
	const view = viewOf(editor);
	let from = -1;
	view.state.doc.descendants((node, pos) => {
		if (from < 0 && node.isText && node.text!.includes(text))
			from = pos + node.text!.indexOf(text) + index;
		return from < 0;
	});
	view.dispatch(
		view.state.tr.setSelection(TextSelection.create(view.state.doc, from, from + length)),
	);
}

const texts = (model: DocumentModel, id: string) => {
	const all = model.blocks.flatMap((block) =>
		block.type === 'table' ? block.rows.flat().flatMap((cell) => cell.paragraphs) : [block],
	);
	return all.find((item) => item.id === id)!.runs.map((run) => run.text);
};

describe('getSelectionRange', () => {
	afterEach(() => document.body.replaceChildren());

	it('gives positions that splitDocxRun and insertDocxField act on in the saved file', async () => {
		const editor = mount();
		// A paragraph added above: the saved file numbers the ones after it again.
		const view = viewOf(editor);
		view.dispatch(view.state.tr.split(1));
		select(editor, 'Hello world', 6, 5);
		const range = editor.getSelectionRange()!;
		expect(range).toEqual({
			start: { paragraphId: 'p2', runIndex: 0, offset: 6 },
			end: { paragraphId: 'p2', runIndex: 0, offset: 11 },
			text: 'world',
		});
		const saved = await editor.saveBytes();
		const split = await splitDocxRun(saved, range.start);
		expect(texts((await loadDocx(split.bytes)).model, 'p2')).toEqual(['Hello ', 'world']);
		const field = await insertDocxField(saved, {
			...range.start,
			instruction: 'MERGEFIELD FirstName',
		});
		expect(texts((await loadDocx(field.bytes)).model, 'p2').join('')).toBe(
			'Hello «FirstName»world',
		);
	});

	it('reaches a table cell paragraph by the id the tools read', async () => {
		const editor = mount();
		select(editor, 'Cell text', 5);
		const range = editor.getSelectionRange()!;
		expect(range.start).toEqual({ paragraphId: 't2-r0c0p0', runIndex: 0, offset: 5 });
		const field = await insertDocxField(await editor.saveBytes(), {
			...range.start,
			instruction: 'MERGEFIELD City',
		});
		expect(texts((await loadDocx(field.bytes)).model, 't2-r0c0p0').join('')).toBe(
			'Cell «City»text',
		);
	});

	it('reports each new selection through selection-change', () => {
		const editor = mount();
		const seen: (DocxSelectionRange | null)[] = [];
		editor.addEventListener('selection-change', (event) => seen.push(event.detail));
		select(editor, 'Intro', 1, 3);
		select(editor, 'Intro', 1, 3);
		select(editor, 'Hello', 2);
		expect(seen).toEqual([
			{
				start: { paragraphId: 'p0', runIndex: 0, offset: 1 },
				end: { paragraphId: 'p0', runIndex: 0, offset: 4 },
				text: 'ntr',
			},
			{
				start: { paragraphId: 'p1', runIndex: 0, offset: 2 },
				end: { paragraphId: 'p1', runIndex: 0, offset: 2 },
				text: '',
			},
		]);
	});
});
