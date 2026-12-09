// @vitest-environment jsdom
import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import { createDocument, sectionsOf, type TextRun } from 'ooxml-core/docx';
import { collectRevisionRanges } from 'ooxml-core/docx/ui';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { closeHistory, undo } from 'prosemirror-history';
import { DocxEditorElement, registerDocxEditor } from './index';
import { insertBreakCommand } from './page-break-command';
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

function mount(runs: TextRun[] = [{ text: 'Hello world' }], notes = false) {
	const model = createDocument();
	model.trackChanges = true;
	model.blocks = [{ type: 'paragraph', id: 'first', runs }];
	if (notes)
		model.footnotes = [
			{ id: '1', blocks: [{ type: 'paragraph', id: 'fn1-p0', runs: [{ text: 'Note' }] }] },
		];
	model.sections = sectionsOf(model);
	const element = document.createElement('docx-editor') as DocxEditorElement;
	element.documentModel = model;
	document.body.append(element);
	return { element, view: (element as unknown as { view: EditorView }).view };
}
const caret = (view: EditorView, from: number, to = from) =>
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to)));
const runs = (element: DocxEditorElement) =>
	(element.documentModel!.blocks[0] as { runs: TextRun[] }).runs;
const ranges = (view: EditorView) =>
	collectRevisionRanges(view.state.doc).map(({ kind, author }) => ({ kind, author }));
function resolve(view: EditorView, mode: 'accept' | 'reject') {
	view.dispatch(closeHistory(view.state.tr));
	expect((mode === 'accept' ? acceptAllChanges : rejectAllChanges)(view)).toBe(true);
	expect(collectRevisionRanges(view.state.doc)).toEqual([]);
}
/** Ctrl+Alt+F (footnote) or Ctrl+Alt+D (endnote). */
function insertNote(view: EditorView, key: 'f' | 'd') {
	view.focus();
	view.dom.dispatchEvent(
		new KeyboardEvent('keydown', {
			key,
			ctrlKey: true,
			altKey: true,
			bubbles: true,
			cancelable: true,
		}),
	);
}
const atoms = (view: EditorView, name: string) => {
	let count = 0;
	view.state.doc.descendants((node) => {
		if (node.type.name === name) count++;
	});
	return count;
};

describe('tracked breaks and note references', () => {
	for (const kind of ['page', 'column'] as const)
		for (const mode of ['accept', 'reject'] as const)
			it(`records an inserted ${kind} break (${mode})`, () => {
				const { element, view } = mount();
				const original = view.state.doc;
				caret(view, 6);
				expect(insertBreakCommand(kind)(view.state, view.dispatch, view)).toBe(true);
				expect(ranges(view)).toEqual([{ kind: 'insert', author: 'Author' }]);
				expect(runs(element)[1]).toMatchObject({
					break: kind,
					revision: { kind: 'insert', author: 'Author' },
				});
				resolve(view, mode);
				if (mode === 'reject') expect(view.state.doc.eq(original)).toBe(true);
				else {
					expect(atoms(view, 'pageBreak')).toBe(1);
					expect(runs(element).some((run) => run.revision)).toBe(false);
				}
			});

	for (const mode of ['accept', 'reject'] as const)
		it(`records a deleted page break (${mode})`, () => {
			const { element, view } = mount([
				{ text: 'Hello' },
				{ text: '', break: 'page' },
				{ text: 'world' },
			]);
			const original = view.state.doc;
			caret(view, 6, 7);
			view.dispatch(view.state.tr.deleteSelection());
			expect(atoms(view, 'pageBreak')).toBe(1);
			expect(ranges(view)).toEqual([{ kind: 'delete', author: 'Author' }]);
			expect(runs(element)[1]).toMatchObject({ break: 'page', revision: { kind: 'delete' } });
			resolve(view, mode);
			if (mode === 'reject') expect(view.state.doc.eq(original)).toBe(true);
			else expect(atoms(view, 'pageBreak')).toBe(0);
		});

	for (const mode of ['accept', 'reject'] as const)
		it(`records an inserted footnote reference (${mode})`, () => {
			const { element, view } = mount();
			caret(view, 6);
			insertNote(view, 'f');
			expect(atoms(view, 'noteReference')).toBe(1);
			expect(ranges(view)).toEqual([{ kind: 'insert', author: 'Author' }]);
			expect(runs(element)[1]).toMatchObject({
				noteReference: { kind: 'footnote', id: '1' },
				revision: { kind: 'insert', author: 'Author' },
			});
			expect(element.documentModel!.footnotes?.map((note) => note.id)).toEqual(['1']);
			resolve(view, mode);
			expect(atoms(view, 'noteReference')).toBe(mode === 'accept' ? 1 : 0);
			expect(element.documentModel!.footnotes ?? []).toHaveLength(mode === 'accept' ? 1 : 0);
			expect(view.state.doc.textContent).toBe(mode === 'accept' ? 'Hello1 world' : 'Hello world');
		});

	it('records a deleted footnote reference and keeps its note until accepted', () => {
		const { element, view } = mount(
			[
				{ text: 'Hello' },
				{ text: '', noteReference: { kind: 'footnote', id: '1' } },
				{ text: ' world' },
			],
			true,
		);
		const original = view.state.doc;
		caret(view, 6, 7);
		view.dispatch(view.state.tr.deleteSelection());
		expect(atoms(view, 'noteReference')).toBe(1);
		expect(ranges(view)).toEqual([{ kind: 'delete', author: 'Author' }]);
		expect(element.documentModel!.footnotes).toHaveLength(1);
		resolve(view, 'reject');
		expect(view.state.doc.eq(original)).toBe(true);
	});

	it('undoes an inserted note reference with its note in one step', () => {
		const { view } = mount();
		const original = view.state.doc;
		caret(view, 6);
		insertNote(view, 'd');
		expect(ranges(view)).toEqual([{ kind: 'insert', author: 'Author' }]);
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(view.state.doc.eq(original)).toBe(true);
	});
});
