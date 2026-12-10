// @vitest-environment jsdom
import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import { createDocument, sectionsOf } from 'ooxml-core/docx';
import { collectRevisionRanges } from 'ooxml-core/docx/ui';
import { TextSelection } from 'prosemirror-state';
import { Fragment, Slice, type Node } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { closeHistory, undo } from 'prosemirror-history';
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

function mount(last = 'Second') {
	const model = createDocument();
	model.trackChanges = true;
	model.blocks = [
		{ type: 'paragraph', id: 'first', align: 'center', runs: [{ text: 'Hello world' }] },
		{ type: 'paragraph', id: 'second', align: 'right', runs: last ? [{ text: last }] : [] },
	];
	model.sections = sectionsOf(model);
	const element = document.createElement('docx-editor') as DocxEditorElement;
	element.documentModel = model;
	document.body.append(element);
	return { element, view: (element as unknown as { view: EditorView }).view };
}

const select = (view: EditorView, from: number, to = from) =>
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to)));
function press(view: EditorView, key: 'Enter' | 'Backspace') {
	view.focus();
	view.dom.dispatchEvent(
		new KeyboardEvent('keydown', {
			key,
			keyCode: key === 'Enter' ? 13 : 8,
			bubbles: true,
			cancelable: true,
		}),
	);
}
const paste = (view: EditorView) =>
	view.pasteHTML('<p>One</p><p>Two</p><p>Three</p>', new Event('paste') as ClipboardEvent);
const marks = (doc: Node) =>
	collectRevisionRanges(doc)
		.filter((range) => range.kind === 'paragraphMark')
		.map((range) => range.author);
const paragraphs = (view: EditorView) => {
	const rows: { id: string; align: string; text: string }[] = [];
	view.state.doc.forEach((node) => {
		const text: string[] = [];
		node.descendants((child) => {
			if (child.isText && !child.marks.some((mark) => mark.type.name === 'deletion'))
				text.push(child.text ?? '');
		});
		rows.push({ id: node.attrs.id, align: node.attrs.align ?? '', text: text.join('') });
	});
	return rows;
};
function resolve(view: EditorView, mode: 'accept' | 'reject') {
	view.dispatch(closeHistory(view.state.tr));
	expect((mode === 'accept' ? acceptAllChanges : rejectAllChanges)(view)).toBe(true);
	expect(collectRevisionRanges(view.state.doc)).toEqual([]);
}

describe('tracked paragraph marks', () => {
	it('records the marks a multi-paragraph paste inserts and keeps the split paragraph', () => {
		const { element, view } = mount();
		const original = view.state.doc;
		select(view, 6);
		paste(view);
		expect(marks(view.state.doc)).toEqual(['Author', 'Author']);
		const [head, middle, tail] = [0, 1, 2].map((index) => view.state.doc.child(index));
		expect(head!.attrs.markRevision).toMatchObject({ kind: 'insert', author: 'Author' });
		expect(middle!.attrs.markRevision).toMatchObject({ kind: 'insert' });
		expect(tail!.attrs).toMatchObject({ id: 'first', align: 'center', markRevision: null });
		expect(new Set([head, middle, tail].map((node) => node!.attrs.id)).size).toBe(3);
		expect(element.documentModel!.blocks[0]).toMatchObject({ markRevision: { kind: 'insert' } });
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(view.state.doc.eq(original)).toBe(true);
	});

	it('restores the paragraph when the pasted marks are rejected', () => {
		const { view } = mount();
		const original = view.state.doc;
		select(view, 6);
		paste(view);
		resolve(view, 'reject');
		expect(view.state.doc.eq(original)).toBe(true);
	});

	it('keeps the pasted paragraphs when they are accepted', () => {
		const { view } = mount();
		select(view, 6);
		paste(view);
		resolve(view, 'accept');
		expect(paragraphs(view).map((row) => row.text)).toEqual([
			'HelloOne',
			'Two',
			'Three world',
			'Second',
		]);
		expect(paragraphs(view)[2]).toMatchObject({ id: 'first', align: 'center' });
	});

	for (const mode of ['accept', 'reject'] as const)
		it(`records Enter over a selection as an inserted mark (${mode})`, () => {
			const { view } = mount();
			const original = view.state.doc;
			select(view, 3, 8);
			press(view, 'Enter');
			expect(marks(view.state.doc)).toEqual(['Author']);
			expect(view.state.doc.firstChild!.attrs.markRevision).toMatchObject({ kind: 'insert' });
			resolve(view, mode);
			if (mode === 'reject') expect(view.state.doc.eq(original)).toBe(true);
			else
				expect(paragraphs(view)).toEqual([
					{ id: expect.any(String), align: 'center', text: 'He' },
					{ id: 'first', align: 'center', text: 'orld' },
					{ id: 'second', align: 'right', text: 'Second' },
				]);
		});

	for (const mode of ['accept', 'reject'] as const)
		it(`records the mark a deletion across paragraphs removes (${mode})`, () => {
			const { view } = mount();
			const original = view.state.doc;
			select(view, 8, 17);
			press(view, 'Backspace');
			expect(view.state.doc.firstChild!.attrs.markRevision).toMatchObject({ kind: 'delete' });
			expect(marks(view.state.doc)).toEqual(['Author']);
			resolve(view, mode);
			if (mode === 'reject') expect(view.state.doc.eq(original)).toBe(true);
			else expect(paragraphs(view)).toEqual([{ id: 'second', align: 'right', text: 'Hello wond' }]);
		});

	it('records Enter over a selection across paragraphs as a deleted and an inserted mark', () => {
		const { view } = mount();
		const original = view.state.doc;
		select(view, 8, 17);
		press(view, 'Enter');
		expect(view.state.doc.child(0).attrs.markRevision).toMatchObject({ kind: 'delete' });
		expect(view.state.doc.child(1).attrs.markRevision).toMatchObject({ kind: 'insert' });
		expect(view.state.doc.child(2).attrs).toMatchObject({ id: 'second', align: 'right' });
		resolve(view, 'accept');
		expect(paragraphs(view).map((row) => row.text)).toEqual(['Hello w', 'ond']);
		expect(undo(view.state, view.dispatch)).toBe(true);
		resolve(view, 'reject');
		expect(view.state.doc.eq(original)).toBe(true);
	});

	it("removes the author's own pending pasted mark when it is deleted", () => {
		const { view } = mount();
		const original = view.state.doc;
		select(view, 6);
		view.pasteHTML('<p>One</p><p>Two</p>', new Event('paste') as ClipboardEvent);
		const head = view.state.doc.firstChild!.nodeSize;
		select(view, 6, head + 4);
		press(view, 'Backspace');
		expect(view.state.doc.eq(original)).toBe(true);
	});

	/** Pastes at the end of the document: in the last paragraph's text, or whole paragraphs after it. */
	function pasteAtEnd(view: EditorView, how: 'caret' | 'closed') {
		const end = view.state.doc.content.size;
		if (how === 'caret') {
			select(view, end - 1);
			view.pasteHTML('<p>One</p><p>Two</p>', new Event('paste') as ClipboardEvent);
			return;
		}
		const { schema } = view.state;
		const paragraph = schema.nodes.paragraph!;
		const pasted = [
			paragraph.create(null, schema.text('One')),
			paragraph.create(null, schema.text('Two')),
		];
		view.dispatch(view.state.tr.replace(end, end, new Slice(Fragment.from(pasted), 0, 0)));
	}
	const terminal = [
		{ name: 'at the end of the last paragraph', last: 'Second', how: 'caret' },
		{ name: 'into an empty last paragraph', last: '', how: 'caret' },
		{ name: 'as whole paragraphs after the last one', last: 'Second', how: 'closed' },
	] as const;
	for (const { name, last, how } of terminal) {
		it(`restores the document when a paste ${name} is rejected`, () => {
			const { view } = mount(last);
			const original = view.state.doc;
			pasteAtEnd(view, how);
			expect(marks(view.state.doc)).toEqual(['Author', 'Author'].slice(how === 'closed' ? 0 : 1));
			resolve(view, 'reject');
			expect(view.state.doc.eq(original)).toBe(true);
		});

		it(`keeps the pasted paragraphs when a paste ${name} is accepted`, () => {
			const { view } = mount(last);
			pasteAtEnd(view, how);
			resolve(view, 'accept');
			const texts = paragraphs(view).map((row) => row.text);
			expect(texts).toEqual(
				how === 'closed'
					? ['Hello world', 'Second', 'One', 'Two']
					: ['Hello world', `${last}One`, 'Two'],
			);
			// The last paragraph still ends with the document's original last mark.
			expect(paragraphs(view).at(-1)).toMatchObject({ id: 'second', align: 'right' });
			expect(new Set(paragraphs(view).map((row) => row.id)).size).toBe(texts.length);
		});
	}
});
