// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createDocument, saveDocx, type DocumentModel } from 'ooxml-core/docx';
import { resetWebfontSessionCache } from '../fonts/webfonts';
import { history, undo } from 'prosemirror-history';
import { EditorState, type Transaction } from 'prosemirror-state';
import {
	DocxWebfonts,
	docxGoogleFontsBase,
	replacesTextOnly,
	WEBFONT_REFRESH_DELAY_MS,
} from './docx-webfonts';
import { modelToDoc } from './model-adapter';
import { schema } from './schema';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();

const BASE = 'https://fonts.example.com/css2';
const notInstalled = () => false;

function calibriDocument(): DocumentModel {
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text: 'Hello', fontFamily: 'Calibri' }] }];
	return model;
}

const webfontLinks = () => document.head.querySelectorAll('link[id^="docx-editor-webfonts"]');

describe('Word webfont option', () => {
	afterEach(() => {
		for (const link of webfontLinks()) link.remove();
		document.body.replaceChildren();
		resetWebfontSessionCache();
		vi.restoreAllMocks();
	});

	it('is off unless the host sets a base URL', () => {
		const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
		expect(docxGoogleFontsBase(undefined)).toBeNull();
		expect(docxGoogleFontsBase(false)).toBeNull();
		expect(docxGoogleFontsBase({ baseUrl: 'ftp://fonts.example.com/css2' })).toBeNull();
		expect(warn).toHaveBeenCalledTimes(1);
		expect(docxGoogleFontsBase({ baseUrl: BASE })).toBe(BASE);
	});

	it.each([
		['unset', undefined],
		['false', false as const],
		['an invalid base URL', { baseUrl: 'https://user:pw@fonts.example.com/css2' }],
	])('adds no <link> when %s', async (_label, option) => {
		vi.spyOn(console, 'warn').mockImplementation(() => {});
		const webfonts = new DocxWebfonts();
		webfonts.option = option;
		const result = await webfonts.prepare(document, calibriDocument(), {
			isLocallyInstalled: notInstalled,
		});
		expect(result.href).toBeNull();
		expect(webfontLinks()).toHaveLength(0);
	});

	it('links the metric clone of a missing family from the host base URL, one link per editor', async () => {
		const first = new DocxWebfonts();
		const second = new DocxWebfonts();
		first.option = { baseUrl: BASE };
		const result = await first.prepare(document, calibriDocument(), {
			isLocallyInstalled: notInstalled,
			timeoutMs: 10,
		});
		expect(result.href).toMatch(/^https:\/\/fonts\.example\.com\/css2\?family=Carlito/);
		const link = document.getElementById(first.linkId);
		expect(link?.getAttribute('href')).toBe(result.href);
		expect(second.linkId).not.toBe(first.linkId);
		// Turning it off removes this editor's stylesheet.
		first.option = false;
		await first.prepare(document, calibriDocument());
		expect(document.getElementById(first.linkId)).toBeNull();
	});

	it('wires the element: off by default, a base URL requests the clone', async () => {
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor);
		expect(editor.googleFonts).toBeUndefined();
		await editor.load(await saveDocx(calibriDocument()));
		expect(webfontLinks()).toHaveLength(0);
		editor.googleFonts = { baseUrl: BASE };
		await vi.waitFor(() => expect(webfontLinks()).toHaveLength(1));
		expect(webfontLinks()[0]?.getAttribute('href')).toContain(`${BASE}?family=Carlito`);
		editor.googleFonts = false;
		await vi.waitFor(() => expect(webfontLinks()).toHaveLength(0));
	});

	it('requests a newly picked font immediately on edit without waiting for reload', async () => {
		const webfonts = new DocxWebfonts();
		webfonts.option = { baseUrl: BASE };
		const model = calibriDocument();
		await webfonts.prepare(document, model, { isLocallyInstalled: notInstalled, timeoutMs: 10 });
		expect(document.getElementById(webfonts.linkId)?.getAttribute('href')).toContain('Carlito');

		// Editing text without changing fonts is a no-op.
		const unchanged = await webfonts.refreshIfChanged(document, model);
		expect(unchanged.href).toBeNull();

		// Picking a new font while editing requests it immediately.
		model.blocks = [
			{ type: 'paragraph', id: 'p', runs: [{ text: 'Hello', fontFamily: 'Roboto' }] },
		];
		const updated = await webfonts.refreshIfChanged(document, model);
		expect(updated.href).toContain('Roboto');
		expect(document.getElementById(webfonts.linkId)?.getAttribute('href')).toContain('Roboto');
	});

	it('checks fonts after typing once editing pauses, and at once after a font is picked', async () => {
		vi.useFakeTimers();
		try {
			const webfonts = new DocxWebfonts();
			webfonts.option = { baseUrl: BASE };
			const model = calibriDocument();
			await webfonts.prepare(document, model, { isLocallyInstalled: notInstalled, timeoutMs: 10 });
			const href = () => document.getElementById(webfonts.linkId)?.getAttribute('href');
			let current: DocumentModel = {
				...model,
				blocks: [{ type: 'paragraph', id: 'p', runs: [{ text: 'Hi', fontFamily: 'Roboto' }] }],
			};
			// Each keystroke restarts the wait; nothing is read until editing pauses.
			webfonts.refreshAfterEdit(document, () => current, false);
			vi.advanceTimersByTime(WEBFONT_REFRESH_DELAY_MS - 1);
			webfonts.refreshAfterEdit(document, () => current, false);
			vi.advanceTimersByTime(WEBFONT_REFRESH_DELAY_MS - 1);
			expect(href()).not.toContain('Roboto');
			await vi.advanceTimersByTimeAsync(WEBFONT_REFRESH_DELAY_MS + 10);
			expect(href()).toContain('Roboto');
			// A picked font is requested without waiting, and cancels the pending check.
			current = {
				...model,
				blocks: [{ type: 'paragraph', id: 'p', runs: [{ text: 'Hi', fontFamily: 'Lato' }] }],
			};
			webfonts.refreshAfterEdit(document, () => current, false);
			webfonts.refreshAfterEdit(document, () => current, true);
			await vi.advanceTimersByTimeAsync(1);
			expect(href()).toContain('Lato');
			// An editor that has gone skips the check.
			const gone = vi.fn(() => undefined);
			webfonts.refreshAfterEdit(document, gone, false);
			await vi.advanceTimersByTimeAsync(WEBFONT_REFRESH_DELAY_MS + 10);
			expect(gone).toHaveBeenCalledTimes(1);
		} finally {
			vi.useRealTimers();
		}
	});

	it('tells text replacement from steps that can pick a font', () => {
		const state = EditorState.create({ doc: modelToDoc(calibriDocument()) });
		const typed = state.tr.insertText('x', 2);
		expect(replacesTextOnly([typed])).toBe(true);
		const bold = schema.marks.bold;
		if (!bold) throw new Error('bold mark missing');
		const marked = state.tr.addMark(1, 3, bold.create());
		expect(replacesTextOnly([typed, marked])).toBe(false);
		expect(replacesTextOnly([state.tr.setNodeMarkup(0, undefined, { align: 'center' })])).toBe(
			false,
		);
	});

	it('takes a split, its new paragraph id and their undo as text replacement', () => {
		const state = EditorState.create({
			doc: modelToDoc(calibriDocument()),
			plugins: [history()],
		});
		const split = state.apply(state.tr.split(2));
		const second = split.doc.child(1);
		const renamed = split.tr.setNodeMarkup(split.doc.child(0).nodeSize, undefined, {
			...second.attrs,
			id: 'p-edit-1',
		});
		expect(replacesTextOnly([state.tr.split(2), renamed])).toBe(true);
		let undone: Transaction | undefined;
		undo(split.apply(renamed), (tr) => (undone = tr));
		expect(undone && replacesTextOnly([undone])).toBe(true);
		const restyled = split.tr.setNodeMarkup(split.doc.child(0).nodeSize, undefined, {
			...second.attrs,
			id: 'p-edit-1',
			style: 'Heading1',
		});
		expect(replacesTextOnly([restyled])).toBe(false);
	});
});
