// @vitest-environment jsdom
import { createDocument, sectionsOf, type DocumentModel } from 'ooxml-core/docx';
import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();
// Closing the story asks the browser to restore the caret; jsdom has no execCommand.
beforeAll(() => {
	Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
});
afterAll(() => {
	delete (document as { execCommand?: unknown }).execCommand;
});

function model(): DocumentModel {
	const document = createDocument();
	document.page = {
		width: 300,
		height: 200,
		marginTop: 20,
		marginRight: 20,
		marginBottom: 20,
		marginLeft: 20,
	};
	document.blocks = Array.from({ length: 30 }, (_, index) => ({
		type: 'paragraph' as const,
		id: `p${index}`,
		runs: [{ text: `Line ${index}` }],
	}));
	document.sections = sectionsOf(document).map((section) => ({
		...section,
		headers: {
			default: { blocks: [{ type: 'paragraph', id: 'h', runs: [{ text: 'Head' }] }] },
		},
	}));
	return document;
}

describe('customization.headerFooterCues in the Print Layout editor', () => {
	afterEach(() => {
		document.body.replaceChildren();
		vi.useRealTimers();
	});

	it('draws, removes and redraws the cues as the option changes while a header is open', async () => {
		vi.useFakeTimers();
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		editor.documentModel = model();
		document.body.append(editor);
		const root = editor.shadowRoot!;
		const view = root.querySelector<HTMLSelectElement>('[aria-label="Layout view"]')!;
		view.value = 'print';
		view.dispatchEvent(new Event('change'));
		vi.advanceTimersByTime(500);
		const pages = root.querySelector<HTMLElement>('.dve-canvas .dve-print-pages')!;
		const sheets = () => pages.querySelectorAll('.dve-print-page');
		expect(sheets().length).toBeGreaterThan(1);
		const cues = () => pages.querySelectorAll('.dve-print-story-cue').length;
		const settle = async () => {
			vi.advanceTimersByTime(50);
			await Promise.resolve();
		};

		sheets()[0]!
			.querySelector('.dve-print-header')!
			.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, clientY: 1 }));
		expect(pages.classList.contains('dve-print-story-editing')).toBe(true);
		expect(cues()).toBe(0);

		editor.customization = { headerFooterCues: true };
		await settle();
		expect(cues()).toBe(sheets().length * 2);

		editor.customization = {};
		await settle();
		expect(cues()).toBe(0);

		editor.customization = { headerFooterCues: true };
		await settle();
		expect(cues()).toBe(sheets().length * 2);

		root.querySelector<HTMLButtonElement>('button[aria-label="Close Header and Footer"]')!.click();
		await settle();
		expect(pages.classList.contains('dve-print-story-editing')).toBe(false);
		expect(cues()).toBe(0);
	});
});
