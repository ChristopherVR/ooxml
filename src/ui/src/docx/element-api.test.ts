// @vitest-environment jsdom
import { mountOutlineRibbon } from './view-outline-ribbon';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createDocument, loadDocx, type DocumentModel } from 'ooxml-core/docx';
import { DocxEditorElement, registerDocxEditor } from './index';
import {
	RIBBON_ACTION_IDS,
	RIBBON_ACTION_LABELS,
	ribbonActionIdForLabel,
	type LegacyRibbonLabel,
} from 'ooxml-core/docx/ui';
import { createRibbon, loadTablePanels } from './ribbon';
import { ribbonControlId } from './ribbon-visibility';
import { must, paragraphAt, quickAccessButton } from './test-support';

registerDocxEditor();

function paragraphs(count: number): DocumentModel {
	const model = createDocument();
	model.page = {
		width: 300,
		height: 200,
		marginTop: 20,
		marginRight: 20,
		marginBottom: 20,
		marginLeft: 20,
	};
	model.blocks = Array.from({ length: count }, (_, index) => ({
		type: 'paragraph' as const,
		id: `p${index}`,
		runs: [{ text: `Paragraph number ${index} with enough words to fill a line or two.` }],
	}));
	return model;
}

function mount(model?: DocumentModel) {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	if (model) editor.documentModel = model;
	document.body.append(editor);
	return editor;
}

function blobBytes(blob: Blob): Promise<Uint8Array> {
	return new Promise((resolve, reject) => {
		const reader = new FileReader();
		reader.onload = () => resolve(new Uint8Array(reader.result as ArrayBuffer));
		reader.onerror = () => reject(reader.error);
		reader.readAsArrayBuffer(blob);
	});
}

const shell = (editor: DocxEditorElement) => editor.shadowRoot!;

describe('dirty tracking and save API', () => {
	afterEach(() => document.body.replaceChildren());

	it('is clean at first, dirty after an edit, and clean after markClean()', async () => {
		const editor = mount();
		const changes: boolean[] = [];
		editor.addEventListener('dirty-change', (event) => changes.push(event.detail));
		expect(editor.dirty).toBe(false);
		const view = (editor as unknown as { view: import('prosemirror-view').EditorView }).view;
		view.dispatch(view.state.tr.insertText('hello', 1));
		expect(editor.dirty).toBe(true);
		view.dispatch(view.state.tr.insertText('!', 1));
		editor.markClean();
		expect(editor.dirty).toBe(false);
		expect(changes).toEqual([true, false]);
		const bar = shell(editor).querySelector('office-ui-title-bar') as HTMLElement & {
			updateComplete: Promise<unknown>;
		};
		await bar.updateComplete;
		expect(bar.shadowRoot!.querySelector('.status')?.textContent ?? '').not.toContain('Unsaved');
	});

	it('becomes clean when a document is loaded or replaced', () => {
		const editor = mount();
		const view = (editor as unknown as { view: import('prosemirror-view').EditorView }).view;
		view.dispatch(view.state.tr.insertText('draft', 1));
		expect(editor.dirty).toBe(true);
		editor.documentModel = createDocument();
		expect(editor.dirty).toBe(false);
	});

	it('save() returns a docx Blob that re-parses to the edited model', async () => {
		const editor = mount(paragraphs(2));
		const view = (editor as unknown as { view: import('prosemirror-view').EditorView }).view;
		view.dispatch(view.state.tr.insertText('Edited: ', 1));
		const blob = await editor.save();
		expect(blob).toBeInstanceOf(Blob);
		expect(blob.type).toBe(
			'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		);
		const parsed = await loadDocx(await blobBytes(blob));
		const first = paragraphAt(parsed.model.blocks, 0);
		expect(first.runs.map((run) => run.text).join('')).toContain('Edited: Paragraph number 0');
		// Saving does not claim the host persisted it.
		expect(editor.dirty).toBe(true);
	});

	it.each([
		['rtf', String.raw`{\rtf1\ansi Hello {\b Word}\par}`],
		[
			'fodt',
			'<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" o:mimetype="application/vnd.oasis.opendocument.text"><o:body><o:text><t:p>Hello Word</t:p></o:text></o:body></o:document>',
		],
	])('opens %s in the editor and saves it with a DOCX filename', async (extension, source) => {
		const editor = mount();
		const picker = must(shell(editor).querySelector<HTMLInputElement>('input.dve-file-input'));
		expect(picker.accept.split(',')).toEqual(
			expect.arrayContaining(['.rtf', '.odt', '.ott', '.fodt']),
		);
		await editor.load(new TextEncoder().encode(source));
		editor.fileName = `Example.${extension}`;
		expect(editor.fileName).toBe('Example.docx');
		const { model } = await loadDocx(await editor.saveBytes());
		expect(
			paragraphAt(model.blocks, 0)
				.runs.map((run) => run.text)
				.join(''),
		).toBe('Hello Word');
	});

	it('download() saves through the same path, names the file and marks the document clean', async () => {
		const editor = mount(paragraphs(1));
		const view = (editor as unknown as { view: import('prosemirror-view').EditorView }).view;
		view.dispatch(view.state.tr.insertText('x', 1));
		const urls: Blob[] = [];
		URL.createObjectURL = vi.fn((blob: Blob | MediaSource) => {
			urls.push(blob as Blob);
			return 'blob:test';
		});
		URL.revokeObjectURL = vi.fn();
		const clicked: string[] = [];
		vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (
			this: HTMLAnchorElement,
		) {
			clicked.push(this.download);
		});
		await editor.download('report');
		expect(clicked).toEqual(['report.docx']);
		expect(urls).toHaveLength(1);
		expect(editor.dirty).toBe(false);
		vi.restoreAllMocks();
	});

	it('File > Save marks the document clean through the same state', async () => {
		const editor = mount(paragraphs(1));
		const view = (editor as unknown as { view: import('prosemirror-view').EditorView }).view;
		view.dispatch(view.state.tr.insertText('x', 1));
		URL.createObjectURL = vi.fn(() => 'blob:test');
		URL.revokeObjectURL = vi.fn();
		vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
		(await quickAccessButton(editor, 'Save')).click();
		await vi.waitFor(() => expect(editor.dirty).toBe(false));
		vi.restoreAllMocks();
	});
});

describe('UI customisation', () => {
	afterEach(() => document.body.replaceChildren());

	it.each(['Insert', 'Review'])('focuses the draft from %s > Add comment', (tab) => {
		const editor = mount(paragraphs(1));
		const root = shell(editor);
		root
			.querySelector<HTMLButtonElement>(
				`.ribbon-panel[data-panel="${tab}"] [aria-label="Add comment"]`,
			)!
			.click();
		const pane = root.querySelector<HTMLElement>('office-ui-comments-pane')!;
		expect(pane.hidden).toBe(false);
		expect(pane.shadowRoot?.activeElement).toBe(pane.shadowRoot?.querySelector('textarea.new'));
		expect(must(editor.documentModel).comments ?? []).toHaveLength(0);
	});

	it('hiddenActions hides the named ribbon controls, empty groups and tabs', () => {
		const editor = mount();
		editor.hiddenActions = [
			'bold',
			'print',
			'show-hidden-text',
			'page-thumbnails',
			'navigation-pane',
			'zoom',
			'zoom-dialog',
			'zoom-actual-size',
			'one-page',
			'multiple-pages',
			'page-width',
			'gridlines',
			'ruler',
			'layout-view',
			'macros',
		];
		const hidden = (label: string) =>
			shell(editor).querySelector(`[aria-label="${label}"]`)!.hasAttribute('data-dve-hidden');
		expect(hidden('Bold')).toBe(true);
		expect(hidden('Italic')).toBe(false);
		expect(shell(editor).querySelector('#dve-panel-view')!.hasAttribute('data-tab-hidden')).toBe(
			true,
		);
		expect(shell(editor).querySelector('#dve-panel-home')!.hasAttribute('data-tab-hidden')).toBe(
			false,
		);
		editor.hiddenActions = [];
		expect(hidden('Bold')).toBe(false);
		expect(shell(editor).querySelector('#dve-panel-view')!.hasAttribute('data-tab-hidden')).toBe(
			false,
		);
	});

	it('applies hiddenActions set before the element connects', () => {
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		editor.hiddenActions = ['italic'];
		document.body.append(editor);
		expect(
			shell(editor).querySelector('[aria-label="Italic"]')!.hasAttribute('data-dve-hidden'),
		).toBe(true);
	});

	it('hides Mailings navigation by action id after changing the display language', () => {
		const editor = mount();
		editor.locale = 'fr';
		editor.hiddenActions = ['first-recipient', 'last-recipient'];
		const root = shell(editor);
		const control = (label: string) => must(root.querySelector(`[aria-label="${label}"]`));
		expect(control('Premier destinataire').hasAttribute('data-dve-hidden')).toBe(true);
		expect(control('Dernier destinataire').hasAttribute('data-dve-hidden')).toBe(true);
		expect(control('Destinataire suivant').hasAttribute('data-dve-hidden')).toBe(false);
	});

	it('showToolbar and show-toolbar hide the ribbon and stay in sync', () => {
		const editor = mount();
		const ribbon = () => shell(editor).querySelector('.dve-ribbon')!;
		expect(editor.showToolbar).toBe(true);
		editor.showToolbar = false;
		expect(ribbon().hasAttribute('data-dve-hidden')).toBe(true);
		expect(editor.getAttribute('show-toolbar')).toBe('false');
		editor.setAttribute('show-toolbar', 'true');
		expect(editor.showToolbar).toBe(true);
		expect(ribbon().hasAttribute('data-dve-hidden')).toBe(false);
		editor.setAttribute('show-toolbar', 'false');
		expect(editor.showToolbar).toBe(false);
		editor.removeAttribute('show-toolbar');
		expect(editor.showToolbar).toBe(true);
	});

	it('showThumbnails opens the rail, reflects to show-thumbnails and follows the View toggle', () => {
		const editor = mount(paragraphs(2));
		const rail = () => shell(editor).querySelector<HTMLElement>('.dve-pages-rail')!;
		expect(editor.showThumbnails).toBe(false);
		expect(rail().hidden).toBe(true);
		editor.showThumbnails = true;
		expect(rail().hidden).toBe(false);
		expect(editor.hasAttribute('show-thumbnails')).toBe(true);
		// Web/draft view: an honest explanation, no page list.
		expect(rail().querySelector('.dve-pages-message')!.textContent).toContain('Print Layout');
		const toggle = shell(editor).querySelector<HTMLButtonElement>(
			'[aria-label="Page thumbnails"]',
		)!;
		expect(toggle.getAttribute('aria-pressed')).toBe('true');
		toggle.click();
		expect(editor.showThumbnails).toBe(false);
		expect(rail().hidden).toBe(true);
		editor.setAttribute('show-thumbnails', '');
		expect(editor.showThumbnails).toBe(true);
	});
});

describe('page rail in Print Layout', () => {
	afterEach(() => {
		document.body.replaceChildren();
		vi.useRealTimers();
	});

	it('lists a thumbnail per laid-out page and emits page-change', async () => {
		vi.useFakeTimers();
		const editor = mount(paragraphs(40));
		const events: { page: number; pageCount: number }[] = [];
		editor.addEventListener('page-change', (event) => events.push(event.detail));
		editor.showThumbnails = true;
		const view = shell(editor).querySelector<HTMLSelectElement>('[aria-label="Layout view"]')!;
		view.value = 'print';
		view.dispatchEvent(new Event('change'));
		vi.advanceTimersByTime(500);
		const pages = shell(editor).querySelectorAll('.dve-canvas .dve-print-page').length;
		expect(pages).toBeGreaterThan(1);
		const options = shell(editor).querySelectorAll('.dve-pages-rail [role="option"]');
		expect(options).toHaveLength(pages);
		expect(events.at(-1)).toEqual({ page: 1, pageCount: pages });
		const bar = shell(editor).querySelector('office-ui-status-bar') as HTMLElement & {
			updateComplete: Promise<unknown>;
		};
		await bar.updateComplete;
		const page = bar.shadowRoot!.querySelector<HTMLElement>('[data-item="page"]')!;
		expect(page.textContent).toBe(`Page 1 of ${pages}`);
		expect(page.title).toContain('approximation');
	});
});

describe('ribbon action ids', () => {
	it('accepts deprecated English labels, maps them to ids and warns', () => {
		const editor = mount();
		const warnings: string[] = [];
		editor.addEventListener('document-warning', (event) =>
			warnings.push((event as CustomEvent<string>).detail),
		);
		editor.hiddenActions = ['Bold', 'italic', 'Not a control' as never];
		expect(editor.hiddenActions).toEqual(['bold', 'italic']);
		expect(warnings).toHaveLength(1);
		expect(warnings[0]).toMatch(/'Bold'.*deprecated/);
		expect(
			shell(editor).querySelector('[aria-label="Bold"]')!.hasAttribute('data-dve-hidden'),
		).toBe(true);
		editor.hiddenActions = ['bold', 'italic'];
		expect(warnings).toHaveLength(1);
	});

	it('uses kebab-case ids and a label for every id, all distinct', () => {
		for (const id of RIBBON_ACTION_IDS) {
			expect(id).toMatch(/^[a-z]+(?:-[a-z]+)*$/);
			expect(RIBBON_ACTION_LABELS[id]).toBeTruthy();
		}
		expect(new Set(Object.values(RIBBON_ACTION_LABELS)).size).toBe(RIBBON_ACTION_IDS.length);
		const legacy: LegacyRibbonLabel = 'Insert table';
		expect(ribbonActionIdForLabel(legacy)).toBe('insert-table');
	});

	it('keeps the Insert and Review comment controls under the same action id', () => {
		const editor = mount();
		const controls = [
			...shell(editor).querySelectorAll<HTMLElement>(
				'.ribbon-panel button[aria-label="Add comment"]',
			),
		];
		expect(controls.map((control) => ribbonControlId(control))).toEqual([
			'add-comment',
			'add-comment',
		]);
		editor.hiddenActions = ['add-comment', 'online-video'];
		expect(controls.every((control) => control.hasAttribute('data-dve-hidden'))).toBe(true);
		expect(
			shell(editor).querySelector('[data-label="Media"]')?.hasAttribute('data-dve-hidden'),
		).toBe(true);
	});

	it('lists exactly the labelled ribbon controls before selecting any tab', async () => {
		const ribbon = createRibbon('en');
		const outline = mountOutlineRibbon(ribbon, 'en');
		await loadTablePanels(ribbon);
		const ids = new Set<string>();
		for (const control of ribbon.querySelectorAll<HTMLElement>(
			'.ribbon-panel button[aria-label], .ribbon-panel select[aria-label], .ribbon-panel input[aria-label]',
		))
			ids.add(ribbonControlId(control) ?? `unmapped:${control.getAttribute('aria-label')}`);
		expect([...ids].sort()).toEqual([...RIBBON_ACTION_IDS].sort());
		outline?.dispose();
	});
});

describe('text selection API', () => {
	// ProseMirror's focus() calls execCommand, which jsdom does not implement.
	beforeEach(() => {
		Object.defineProperty(document, 'execCommand', { value: vi.fn(), configurable: true });
	});
	afterEach(() => {
		document.body.replaceChildren();
		delete (document as { execCommand?: unknown }).execCommand;
	});

	it('hands the caret to a host and puts it back after the document is replaced', () => {
		const editor = mount(paragraphs(2));
		expect(editor.getTextSelection()).toEqual({ from: 1, to: 1 });
		editor.focusText({ from: 5, to: 9 });
		expect(editor.getTextSelection()).toEqual({ from: 5, to: 9 });
		editor.documentModel = paragraphs(2);
		expect(editor.getTextSelection()).toEqual({ from: 1, to: 1 });
		// A range past the end of the new document is clamped to it.
		editor.focusText({ from: 5, to: 100000 });
		const back = editor.getTextSelection()!;
		expect(back.from).toBe(5);
		expect(back.to).toBeLessThan(1000);
		expect(shell(editor).activeElement?.classList.contains('ProseMirror')).toBe(true);
	});
});
