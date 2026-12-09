// @vitest-environment jsdom
import { afterEach, expect, it } from 'vitest';
import { createDocument, saveDocx, type DocumentModel, type TextRun } from 'ooxml-core/docx';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { closeHistory } from 'prosemirror-history';
import { DocxEditorElement } from './index';
import './index';
import { withBlankHeaderFooter } from './header-footer-commands';
import { rejectAllChanges } from './review-commands';

let editor: DocxEditorElement | undefined;
afterEach(() => {
	editor?.remove();
	editor = undefined;
});

async function open(track: boolean) {
	let model = withBlankHeaderFooter(createDocument(), 'headers', () => 'h');
	model = withBlankHeaderFooter(model, 'footers', () => 'f');
	model.trackChanges = track;
	model.sections![0]!.headers!.default!.blocks = [
		{ type: 'paragraph', id: 'hp', runs: [{ text: 'Header' }] },
	];
	model.sections![0]!.footers!.default!.blocks = [
		{ type: 'paragraph', id: 'fp', runs: [{ text: 'Footer' }] },
	];
	model.footnotes = [
		{ id: '1', blocks: [{ type: 'paragraph', id: 'np', runs: [{ text: 'Note' }] }] },
	];
	model.blocks = [
		{
			type: 'paragraph',
			id: 'b',
			runs: [{ text: 'Body' }, { text: '', noteReference: { kind: 'footnote', id: '1' } }],
		},
	];
	editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	await editor.load(await saveDocx(model));
	return editor;
}

const STORIES = {
	header: '.dve-header [data-slot="default"]',
	footer: '.dve-footer [data-slot="default"]',
	note: 'li[data-docx-note-id="1"]',
} as const;

function storyRuns(model: DocumentModel, story: keyof typeof STORIES): TextRun[] {
	const blocks =
		story === 'note'
			? model.footnotes![0]!.blocks
			: model.sections![0]![story === 'header' ? 'headers' : 'footers']!.default!.blocks;
	return blocks.flatMap((block) => (block.type === 'paragraph' ? block.runs : []));
}
const text = (runs: TextRun[]) => runs.map((run) => run.text).join('');

/** Double-clicks the story, types X after its first letter and deletes its third letter. */
function edit(element: DocxEditorElement, story: keyof typeof STORIES) {
	const slot = element.shadowRoot!.querySelector<HTMLElement>(STORIES[story])!;
	slot.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
	const view = (
		element as unknown as { core: { parts: { activeView(): EditorView } } }
	).core.parts.activeView();
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 2)));
	view.dispatch(view.state.tr.insertText('X'));
	view.dispatch(view.state.tr.delete(4, 5));
	view.dom.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
}

for (const story of ['header', 'footer', 'note'] as const)
	it(`records typing and deleting in an existing ${story} as tracked changes`, async () => {
		const element = await open(true);
		const before = text(storyRuns(element.documentModel!, story));
		edit(element, story);
		const runs = storyRuns(element.documentModel!, story);
		expect(text(runs)).toBe(`${before[0]}X${before.slice(1)}`);
		expect(runs.find((run) => run.text === 'X')?.revision).toMatchObject({
			kind: 'insert',
			author: 'Author',
		});
		expect(runs.filter((run) => run.revision?.kind === 'delete').map((run) => run.text)).toEqual([
			before[2],
		]);
		const view = (element as unknown as { view: EditorView }).view;
		view.dispatch(closeHistory(view.state.tr));
		expect(rejectAllChanges(view)).toBe(true);
		expect(text(storyRuns(element.documentModel!, story))).toBe(before);
		expect(storyRuns(element.documentModel!, story).some((run) => run.revision)).toBe(false);
	});

it('edits a header untracked when Track Changes is off', async () => {
	const element = await open(false);
	edit(element, 'header');
	const runs = storyRuns(element.documentModel!, 'header');
	expect(text(runs)).toBe('HXeder');
	expect(runs.some((run) => run.revision)).toBe(false);
});
