// @vitest-environment jsdom
// What a version changes outside the text of the body, and the versions that steps cannot show.
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createDocument, saveDocx, type DocumentModel, type Paragraph } from 'ooxml-core/docx';
import { loadDocument } from 'ooxml-core/docx/load';
import { registerDocxEditor, type DocxEditorElement } from '../index';
import {
	changedBySomebody,
	coreOf,
	fileOf,
	openEditor,
	paragraphsOf,
	show,
	textsOf,
	type,
	viewOf,
} from './test-editor';
import { showVersion } from './show';

registerDocxEditor();
afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const line = (id: string, text: string): Paragraph => ({ type: 'paragraph', id, runs: [{ text }] });
const modelOf = (editor: DocxEditorElement) => coreOf(editor).model;
const headerOf = (model: DocumentModel) =>
	textsOf({ blocks: model.sections![0]!.headers!.default!.blocks });

/** A file with a header, a footnote and a comment. */
async function richFile(): Promise<Uint8Array> {
	const { model } = await loadDocument(await saveDocx(createDocument()));
	const [section] = model.sections!;
	return saveDocx({
		...createDocument(),
		sections: [
			{
				...section!,
				endsAtBlockId: 'b',
				headers: { default: { partName: 'word/header1.xml', blocks: [line('h', 'Head')] } },
			},
		],
		blocks: [
			{ type: 'paragraph', id: 'a', runs: [{ text: 'One', commentIds: ['0'] }] },
			line('b', 'Two'),
		],
		comments: [{ id: '0', author: 'Ann', text: 'A remark' }],
	} as DocumentModel);
}

describe('showVersion outside the body', () => {
	it('takes headers, comments and styles of the version and keeps the undo of the text', async () => {
		const file = await richFile();
		const editor = await openEditor(file);
		type(viewOf(editor), 'Two', ' mine');
		const stored = await changedBySomebody(await editor.saveBytes(), (model) => {
			model.sections![0]!.headers!.default!.blocks = [line('h', 'Head theirs')];
			model.comments![0]!.text = 'A remark, changed';
		});
		expect(await show(editor, stored)).toBe('steps');
		expect(headerOf(modelOf(editor))).toEqual(['Head theirs']);
		expect(modelOf(editor).comments![0]!.text).toBe('A remark, changed');
		editor.undo();
		expect(textsOf(modelOf(editor))).toEqual(['One', 'Two']);
		const { model } = await loadDocument(await editor.saveBytes());
		expect(textsOf(model)).toEqual(['One', 'Two']);
		expect(headerOf(model)).toEqual(['Head theirs']);
		expect(model.comments![0]!.text).toBe('A remark, changed');
	});

	it('shows a change by others in a header that is open, and keeps it open', async () => {
		const file = await richFile();
		const editor = await openEditor(file);
		const { parts } = coreOf(editor);
		editor
			.shadowRoot!.querySelector('[data-slot="default"]')!
			.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
		const story = parts.activeView()!;
		expect(story.state.doc.textContent).toBe('Head');
		type(story, 'Head', ' mine');
		const stored = await changedBySomebody(await editor.saveBytes(), (model) => {
			paragraphsOf(model)[1]!.runs = [{ text: 'Two theirs' }];
		});
		// The header is as this user made it: that can still be undone.
		expect(await show(editor, stored)).toBe('steps');
		expect(editor.canUndo()).toBe(true);
		const next = await changedBySomebody(await editor.saveBytes(), (model) => {
			model.sections![0]!.headers!.default!.blocks = [line('h', 'The Head mine')];
		});
		// An undo step holds the header whole, so it would take back what others wrote in it.
		expect(await show(editor, next)).toBe('restarted');
		expect(parts.activeView()).toBe(story);
		expect(story.state.doc.textContent).toBe('The Head mine');
		type(story, 'mine', '!');
		const { model } = await loadDocument(await editor.saveBytes());
		expect(headerOf(model)).toEqual(['The Head mine!']);
		expect(textsOf(model)).toEqual(['One', 'Two theirs']);
	});

	it('shows a version that differs only outside the document on screen', async () => {
		const file = await fileOf('One');
		const editor = await openEditor(file);
		const stored = await changedBySomebody(file, (model) => {
			model.properties = { title: 'Theirs' };
		});
		expect(await show(editor, stored)).toBe('unchanged');
		expect(modelOf(editor).properties?.title).toBe('Theirs');
		expect(await editor.saveBytes()).toEqual(stored);
	});

	it.each([
		['fails', true],
		['is refused', false],
	])('replaces the content when the change %s', async (_name, isFailing) => {
		const file = await fileOf('One', 'Two');
		const editor = await openEditor(file);
		editor.readOnly = true;
		const core = coreOf(editor);
		const { loaded } = core;
		const stored = await changedBySomebody(file, (model) => {
			paragraphsOf(model)[1]!.runs = [{ text: 'Theirs' }];
		});
		vi.spyOn(core, 'applyTransaction').mockImplementationOnce(() => {
			if (isFailing) throw new Error('no');
		});
		const replace = vi.fn(async () => {
			// Nothing of the version is left behind the open document by then.
			expect(core.loaded).toBe(loaded);
			await core.live!.element.replace(stored, 'saved');
		});
		const shown = await showVersion({
			core,
			version: { bytes: stored, hasUnsaved: false },
			mine: () => editor.saveBytes(),
			read: (bytes) => loadDocument(bytes),
			check: () => undefined,
			replace,
		});
		expect(shown).toBe('replaced');
		expect(textsOf(modelOf(editor))).toEqual(['One', 'Theirs']);
		expect(editor.dirty).toBe(false);
		expect(editor.readOnly).toBe(true);
	});

	it('changes one paragraph of a long document by one small step', async () => {
		const file = await fileOf(...Array.from({ length: 2_000 }, (_, index) => `Line ${index}`));
		const editor = await openEditor(file);
		type(viewOf(editor), 'Line 1500', ' mine');
		const stored = await changedBySomebody(await editor.saveBytes(), (model) => {
			paragraphsOf(model)[3]!.runs = [{ text: 'Line 3 theirs' }];
		});
		const applied = vi.spyOn(coreOf(editor), 'applyTransaction');
		const rows = [...viewOf(editor).dom.children];
		expect(await show(editor, stored)).toBe('steps');
		const { steps } = applied.mock.calls[0]![0];
		expect(steps).toHaveLength(1);
		expect(JSON.stringify(steps[0]!.toJSON()).length).toBeLessThan(200);
		const now = new Set(viewOf(editor).dom.children);
		expect(rows.filter((row) => !now.has(row)).length).toBeLessThanOrEqual(1);
	}, 60_000);
});
