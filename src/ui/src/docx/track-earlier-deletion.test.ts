// @vitest-environment jsdom
import { afterEach, beforeAll, expect, it } from 'vitest';
import { createDocument, sectionsOf, type TextRun } from 'ooxml-core/docx';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { closeHistory } from 'prosemirror-history';
import { DocxEditorElement, registerDocxEditor } from './index';
import { rejectAllChanges } from './review-commands';

registerDocxEditor();
beforeAll(() => {
	Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
	Object.assign(Range.prototype, {
		getClientRects: () => [],
		getBoundingClientRect: () => ({ top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0 }),
	});
});
afterEach(() => document.body.replaceChildren());

const lise = { kind: 'delete', id: '9', author: 'Lise', date: '2024-01-01T00:00:00Z' } as const;

function mount(deleted: TextRun) {
	const model = createDocument();
	model.trackChanges = true;
	model.blocks = [
		{ type: 'paragraph', id: 'p', runs: [{ text: 'Hello' }, deleted, { text: 'world' }] },
	];
	model.sections = sectionsOf(model);
	const element = document.createElement('docx-editor') as DocxEditorElement;
	element.reviewAuthor = 'Ann';
	element.documentModel = model;
	document.body.append(element);
	return { element, view: (element as unknown as { view: EditorView }).view };
}
const runs = (element: DocxEditorElement) =>
	(element.documentModel!.blocks[0] as { runs: TextRun[] }).runs;
const authors = (element: DocxEditorElement) =>
	runs(element).map((run) => [run.text, run.break ?? '', run.revision?.author ?? '']);

for (const [name, deleted] of Object.entries({
	text: { text: 'gone', revision: lise },
	'page break': { text: '', break: 'page', revision: lise },
} satisfies Record<string, TextRun>))
	it(`keeps another reviewer's deletion of ${name} when a deletion covers it`, () => {
		const { element, view } = mount(deleted);
		const size = view.state.doc.firstChild!.content.size;
		// Deleting only what Lise already deleted changes nothing.
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 6, size - 4)));
		view.dispatch(view.state.tr.deleteSelection());
		expect(authors(element)).toEqual([
			['Hello', '', ''],
			[deleted.text, deleted.break ?? '', 'Lise'],
			['world', '', ''],
		]);
		// A deletion around it marks only the live text as Ann's.
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 4, size - 1)));
		view.dispatch(view.state.tr.deleteSelection());
		expect(authors(element)).toEqual([
			['Hel', '', ''],
			['lo', '', 'Ann'],
			[deleted.text, deleted.break ?? '', 'Lise'],
			['wor', '', 'Ann'],
			['ld', '', ''],
		]);
		// Rejecting Ann's changes gives back Lise's deletion untouched.
		view.dispatch(closeHistory(view.state.tr));
		rejectAllChanges(view, { authors: ['Ann'] });
		expect(authors(element)).toEqual([
			['Hello', '', ''],
			[deleted.text, deleted.break ?? '', 'Lise'],
			['world', '', ''],
		]);
	});
