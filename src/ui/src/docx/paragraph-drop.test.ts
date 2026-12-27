// @vitest-environment jsdom
import { createDocument, type Paragraph } from 'ooxml-core/docx';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterAll, afterEach, beforeAll, describe, expect, it } from 'vitest';
import type { DocxEditorElement } from './index';
import './index';

// ProseMirror's focus() calls execCommand, which jsdom does not implement.
beforeAll(() => {
	Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
});
afterAll(() => void Reflect.deleteProperty(document, 'execCommand'));

const editors: DocxEditorElement[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) editor.remove();
	document.body.innerHTML = '';
});

function mountEditor(blocks: Paragraph[]): { editor: DocxEditorElement; view: EditorView } {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	const model = createDocument();
	model.blocks = blocks;
	editor.documentModel = model;
	const view = (editor as unknown as { view: EditorView }).view;
	return { editor, view };
}

function paragraphStart(view: EditorView, index: number): number {
	let pos = 1;
	for (let i = 0; i < index; i++) pos += view.state.doc.child(i).nodeSize;
	return pos;
}

function dropSelection(view: EditorView, from: number, to: number, targetPos: number, move = true) {
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to)));
	view.dragging = { slice: view.state.selection.content(), move };
	view.posAtCoords = () => ({ pos: targetPos, inside: -1, affinity: 0 });
	const event = new Event('drop', { bubbles: true, cancelable: true });
	Object.assign(event, {
		dataTransfer: { getData: () => '' },
		ctrlKey: !move,
		altKey: !move,
	});
	view.dom.dispatchEvent(event);
}

describe('dragging a paragraph together with its paragraph mark', () => {
	it('preserves the drop target paragraph formatting and does not leak the following paragraph formatting', () => {
		const { view } = mountEditor([
			{ type: 'paragraph', id: 'p1', align: 'center', runs: [{ text: 'one' }] },
			{
				type: 'paragraph',
				id: 'p2',
				style: 'Heading1',
				align: 'right',
				runs: [{ text: 'two' }],
			},
			{ type: 'paragraph', id: 'p3', align: 'left', runs: [{ text: 'three' }] },
		]);

		// Select p1 together with its paragraph mark (start of p1 to start of p2) and drop at start of p3.
		dropSelection(view, paragraphStart(view, 0), paragraphStart(view, 1), paragraphStart(view, 2));

		const result = view.state.doc.children.map((node) => ({
			text: node.textContent,
			style: node.attrs.style,
			align: node.attrs.align,
		}));
		expect(result).toEqual([
			{ text: 'two', style: 'Heading1', align: 'right' },
			{ text: 'one', style: '', align: 'center' },
			{ text: 'three', style: '', align: 'left' },
		]);
	});

	// Word 16.0.20625, the first paragraph's text and mark put into the third (Range.FormattedText):
	// "thone" and "ree", or "threeone" and an empty paragraph, the last one always formatted as the
	// third was. Word also centres the first of the two as the mark was; here it keeps its formatting.
	it('splits the paragraph it is dropped in, which keeps its formatting', () => {
		const blocks: Paragraph[] = [
			{ type: 'paragraph', id: 'p1', align: 'center', runs: [{ text: 'one' }] },
			{
				type: 'paragraph',
				id: 'p2',
				style: 'Heading1',
				align: 'right',
				runs: [{ text: 'two' }],
			},
			{ type: 'paragraph', id: 'p3', align: 'left', runs: [{ text: 'three' }] },
		];

		const middle = mountEditor(structuredClone(blocks));
		dropSelection(
			middle.view,
			paragraphStart(middle.view, 0),
			paragraphStart(middle.view, 1),
			paragraphStart(middle.view, 2) + 2,
		);
		expect(
			middle.view.state.doc.children.map((node) => ({
				text: node.textContent,
				style: node.attrs.style,
				align: node.attrs.align,
			})),
		).toEqual([
			{ text: 'two', style: 'Heading1', align: 'right' },
			{ text: 'thone', style: '', align: 'left' },
			{ text: 'ree', style: '', align: 'left' },
		]);

		const end = mountEditor(structuredClone(blocks));
		dropSelection(
			end.view,
			paragraphStart(end.view, 0),
			paragraphStart(end.view, 1),
			paragraphStart(end.view, 2) + 'three'.length,
		);
		expect(
			end.view.state.doc.children.map((node) => ({
				text: node.textContent,
				style: node.attrs.style,
				align: node.attrs.align,
			})),
		).toEqual([
			{ text: 'two', style: 'Heading1', align: 'right' },
			{ text: 'threeone', style: '', align: 'left' },
			{ text: '', style: '', align: 'left' },
		]);
	});

	it('does not leak the following paragraph formatting when dragging a partial paragraph with its mark', () => {
		const { view } = mountEditor([
			{ type: 'paragraph', id: 'p1', align: 'center', runs: [{ text: 'one' }] },
			{
				type: 'paragraph',
				id: 'p2',
				style: 'Heading1',
				align: 'right',
				runs: [{ text: 'two' }],
			},
			{ type: 'paragraph', id: 'p3', align: 'left', runs: [{ text: 'three' }] },
		]);

		// Select "ne" + p1's paragraph mark (from offset 1 of p1 to start of p2) and drop inside "three".
		dropSelection(
			view,
			paragraphStart(view, 0) + 1,
			paragraphStart(view, 1),
			paragraphStart(view, 2) + 2,
		);

		const result = view.state.doc.children.map((node) => ({
			text: node.textContent,
			style: node.attrs.style,
			align: node.attrs.align,
		}));
		expect(result).toEqual([
			{ text: 'otwo', style: '', align: 'center' },
			{ text: 'thne', style: '', align: 'left' },
			{ text: 'ree', style: '', align: 'left' },
		]);
	});

	it('does not leak formatting on Ctrl+drag copy or when followed by a table', () => {
		const { view } = mountEditor([
			{ type: 'paragraph', id: 'p1', align: 'center', runs: [{ text: 'one' }] },
			{
				type: 'paragraph',
				id: 'p2',
				style: 'Heading1',
				align: 'right',
				runs: [{ text: 'two' }],
			},
			{ type: 'paragraph', id: 'p3', align: 'left', runs: [{ text: 'three' }] },
		]);

		dropSelection(
			view,
			paragraphStart(view, 0),
			paragraphStart(view, 1),
			paragraphStart(view, 2),
			false,
		);

		expect(
			view.state.doc.children.map((node) => ({
				text: node.textContent,
				style: node.attrs.style,
				align: node.attrs.align,
			})),
		).toEqual([
			{ text: 'one', style: '', align: 'center' },
			{ text: 'two', style: 'Heading1', align: 'right' },
			{ text: 'one', style: '', align: 'center' },
			{ text: 'three', style: '', align: 'left' },
		]);

		// Paragraph followed by a table: dragging p1 + mark does not insert an empty table into p3. The
		// table keeps its text and, as in Word, an empty paragraph before it.
		const editor2 = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor2);
		editors.push(editor2);
		const model = createDocument();
		model.blocks = [
			{ type: 'paragraph', id: 'p1', align: 'center', runs: [{ text: 'one' }] },
			{
				type: 'table',
				id: 't1',
				rows: [
					[
						{
							paragraphs: [
								{ type: 'paragraph', id: 'p2', style: 'Heading1', runs: [{ text: 'cell' }] },
							],
						},
					],
				],
			},
			{ type: 'paragraph', id: 'p3', align: 'left', runs: [{ text: 'three' }] },
		];
		editor2.documentModel = model;
		const view2 = (editor2 as unknown as { view: EditorView }).view;
		const tableCellStart = view2.state.doc.child(0).nodeSize + 4;
		const p3Start = view2.state.doc.child(0).nodeSize + view2.state.doc.child(1).nodeSize + 1;
		dropSelection(view2, 1, tableCellStart, p3Start);
		expect(view2.state.doc.children.map((node) => [node.type.name, node.textContent])).toEqual([
			['paragraph', ''],
			['table', 'cell'],
			['paragraph', 'one'],
			['paragraph', 'three'],
		]);
		expect(view2.state.doc.child(2).attrs.align).toBe('center');
		expect(view2.state.doc.child(3).attrs.align).toBe('left');
	});

	it('preserves inline dragging when no paragraph mark is included', () => {
		const { view } = mountEditor([
			{ type: 'paragraph', id: 'p1', align: 'center', runs: [{ text: 'one' }] },
			{
				type: 'paragraph',
				id: 'p2',
				style: 'Heading1',
				align: 'right',
				runs: [{ text: 'two' }],
			},
			{ type: 'paragraph', id: 'p3', align: 'left', runs: [{ text: 'three' }] },
		]);

		// Select only "one" without its paragraph mark (1..4) and drop at start of p3.
		dropSelection(
			view,
			paragraphStart(view, 0),
			paragraphStart(view, 0) + 'one'.length,
			paragraphStart(view, 2),
		);

		expect(
			view.state.doc.children.map((node) => ({
				text: node.textContent,
				style: node.attrs.style,
				align: node.attrs.align,
			})),
		).toEqual([
			{ text: '', style: '', align: 'center' },
			{ text: 'two', style: 'Heading1', align: 'right' },
			{ text: 'onethree', style: '', align: 'left' },
		]);
	});

	const paragraphs = (): Paragraph[] => [
		{ type: 'paragraph', id: 'p1', align: 'center', runs: [{ text: 'one' }] },
		{ type: 'paragraph', id: 'p2', align: 'right', runs: [{ text: 'two' }] },
		{ type: 'paragraph', id: 'p3', align: 'left', runs: [{ text: 'three' }] },
	];

	it('leaves a paragraph dropped on itself where it is', () => {
		const { view } = mountEditor(paragraphs());
		const before = view.state.doc;
		dropSelection(
			view,
			paragraphStart(view, 0) + 1,
			paragraphStart(view, 1),
			paragraphStart(view, 0) + 2,
		);
		expect(view.state.doc.eq(before)).toBe(true);
	});

	it('takes several paragraphs with their marks, and selects them', () => {
		const { view } = mountEditor(paragraphs());
		dropSelection(
			view,
			paragraphStart(view, 0),
			paragraphStart(view, 2),
			paragraphStart(view, 2),
			false,
		);
		expect(view.state.doc.children.map((node) => [node.textContent, node.attrs.align])).toEqual([
			['one', 'center'],
			['two', 'right'],
			['one', 'center'],
			['two', 'right'],
			['three', 'left'],
		]);
		const { from, to } = view.state.selection;
		expect(view.state.doc.textBetween(from, to, '|')).toBe('one|two');
	});

	it('drops a paragraph dragged within a table cell as a paragraph', () => {
		const { view } = mountEditor([
			{
				type: 'table',
				id: 't1',
				rows: [[{ paragraphs: paragraphs() }]],
			} as unknown as Paragraph,
			{ type: 'paragraph', id: 'p9', runs: [{ text: 'end' }] },
		]);
		const starts: number[] = [];
		view.state.doc.descendants((node, pos) => {
			if (node.type.name === 'paragraph') starts.push(pos + 1);
		});
		dropSelection(view, starts[0]!, starts[1]!, starts[2]!);
		const cell = view.state.doc.child(0).firstChild!.firstChild!;
		expect(cell.children.map((node) => [node.textContent, node.attrs.align])).toEqual([
			['two', 'right'],
			['one', 'center'],
			['three', 'left'],
		]);
	});
});
