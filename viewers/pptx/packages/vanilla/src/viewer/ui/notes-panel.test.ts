import type { Window as HappyWindow } from 'happy-dom';
import type { PptxSlide, PptxTextStyleLevels } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { createTranslator } from '../i18n';
import { createNotesPanel } from './notes-panel';

function buildSlide(overrides: Partial<PptxSlide> = {}): PptxSlide {
	return {
		id: 'slide-1',
		rId: 'rId1',
		slideNumber: 1,
		elements: [],
		...overrides,
	};
}

function textarea(el: HTMLElement): HTMLTextAreaElement {
	const found = el.querySelector('.pptxv-notes-textarea');
	if (!found) {
		throw new Error('textarea not found');
	}
	return found as HTMLTextAreaElement;
}

function richEditor(el: HTMLElement): HTMLElement {
	const found = el.querySelector<HTMLElement>('.pptxv-notes-rich-editor');
	if (!found) {
		throw new Error('rich editor not found');
	}
	return found;
}

/** A control inside the shared notes toolbar's open shadow root. */
function toolbarControl(el: HTMLElement, selector: string): HTMLButtonElement | null {
	const host = el.querySelector('pptx-ui-notes-toolbar');
	return host?.shadowRoot?.querySelector<HTMLButtonElement>(selector) ?? null;
}

describe('createNotesPanel', () => {
	it('renders the current slide notes text', () => {
		const t = createTranslator();
		const panel = createNotesPanel(document, t, vi.fn(), vi.fn());
		panel.update({ slide: buildSlide({ notes: 'Remember the demo.' }), editable: false });
		expect(textarea(panel.el).value).toBe('Remember the demo.');
	});

	it('renders an empty textarea and the "no slide" placeholder without a slide', () => {
		const t = createTranslator();
		const panel = createNotesPanel(document, t, vi.fn(), vi.fn());
		panel.update({ slide: undefined, editable: false });
		const ta = textarea(panel.el);
		expect(ta.value).toBe('');
		expect(ta.disabled).toBeTruthy();
		expect(ta.placeholder).toBe(t('pptx.notes.noSlide'));
	});

	it('is readonly in view-only mode and editable when editable is true', () => {
		const t = createTranslator();
		const panel = createNotesPanel(document, t, vi.fn(), vi.fn());
		const slide = buildSlide({ notes: 'hello' });

		panel.update({ slide, editable: false });
		expect(textarea(panel.el).readOnly).toBeTruthy();
		expect(textarea(panel.el).placeholder).toBe(t('pptx.notes.noNotes'));

		panel.update({ slide, editable: true });
		expect(textarea(panel.el).readOnly).toBeFalsy();
		expect(textarea(panel.el).placeholder).toBe(t('pptx.notes.addSpeakerNotes'));
	});

	it('reseeds the textarea only when the slide id changes', () => {
		const t = createTranslator();
		const panel = createNotesPanel(document, t, vi.fn(), vi.fn());
		const slideA = buildSlide({ id: 'a', notes: 'Notes A' });
		panel.update({ slide: slideA, editable: true });
		expect(textarea(panel.el).value).toBe('Notes A');

		// Simulate an in-progress edit: the live DOM value diverges from the
		// slide's stored notes. A re-render with the SAME slide id must not
		// stomp it (this is what keeps typing from being interrupted).
		textarea(panel.el).value = 'still typing...';
		panel.update({ slide: buildSlide({ id: 'a', notes: 'Notes A' }), editable: true });
		expect(textarea(panel.el).value).toBe('still typing...');

		// A genuine slide swap (different id) DOES reseed.
		const slideB = buildSlide({ id: 'b', notes: 'Notes B' });
		panel.update({ slide: slideB, editable: true });
		expect(textarea(panel.el).value).toBe('Notes B');
	});

	it('commits the plain text on change/blur only when editable', () => {
		const onCommit = vi.fn();
		const t = createTranslator();
		const panel = createNotesPanel(document, t, vi.fn(), onCommit);
		const slide = buildSlide({ notes: 'original' });

		panel.update({ slide, editable: false });
		const ta = textarea(panel.el);
		ta.value = 'edited while read-only';
		ta.dispatchEvent(new Event('change'));
		expect(onCommit).not.toHaveBeenCalled();

		panel.update({ slide, editable: true });
		ta.value = 'edited notes';
		ta.dispatchEvent(new Event('change'));
		expect(onCommit).toHaveBeenCalledExactlyOnceWith(
			'edited notes',
			[{ text: 'edited notes', style: {} }],
			'slide-1',
		);

		ta.value = 'edited again';
		ta.dispatchEvent(new Event('blur'));
		expect(onCommit).toHaveBeenLastCalledWith(
			'edited again',
			[{ text: 'edited again', style: {} }],
			'slide-1',
		);
	});

	it('shows an undo or an edit made elsewhere, and a blur without an edit commits nothing', () => {
		const onCommit = vi.fn();
		const panel = createNotesPanel(document, createTranslator(), vi.fn(), onCommit);
		panel.update({ slide: buildSlide({ notes: 'Old notes' }), editable: true });
		panel.update({ slide: buildSlide({ notes: 'From the Notes Page' }), editable: true });
		expect(richEditor(panel.el).textContent).toBe('From the Notes Page');
		expect(textarea(panel.el).value).toBe('From the Notes Page');
		richEditor(panel.el).dispatchEvent(new Event('blur'));
		textarea(panel.el).dispatchEvent(new Event('blur'));
		expect(onCommit).not.toHaveBeenCalled();
	});

	it('commits one plain edit once, though it fires change and blur', () => {
		const onCommit = vi.fn();
		const panel = createNotesPanel(document, createTranslator(), vi.fn(), onCommit);
		panel.update({ slide: buildSlide({ notes: 'Old notes' }), editable: true });
		const ta = textarea(panel.el);
		ta.value = 'One edit';
		for (const type of ['input', 'change', 'blur']) {
			ta.dispatchEvent(new Event(type));
		}
		expect(onCommit).toHaveBeenCalledOnce();
	});

	it('commits rich content as plain text and segments on blur', () => {
		const onCommit = vi.fn();
		const panel = createNotesPanel(document, createTranslator(), vi.fn(), onCommit);
		panel.update({ slide: buildSlide({ notes: 'original' }), editable: true });

		const editor = richEditor(panel.el);
		editor.innerHTML = '<strong>Bold</strong> note';
		editor.dispatchEvent(new Event('blur'));

		expect(onCommit).toHaveBeenLastCalledWith(
			'Bold note',
			expect.arrayContaining([expect.objectContaining({ text: 'Bold', style: { bold: true } })]),
			'slide-1',
		);
	});

	it('does not write typed notes into another presentation', async () => {
		const onCommit = vi.fn();
		const panel = createNotesPanel(document, createTranslator(), vi.fn(), onCommit);
		panel.update({ slide: buildSlide({ notes: 'Old' }), editable: true, deckLoad: 1 });
		const ta = textarea(panel.el);
		ta.value = 'Typed';
		ta.dispatchEvent(new Event('input'));
		panel.update({ slide: buildSlide({ notes: 'Its own' }), editable: true, deckLoad: 2 });
		await Promise.resolve();
		ta.dispatchEvent(new Event('blur'));
		expect(ta.value).toBe('Its own');
		expect(onCommit).not.toHaveBeenCalled();
	});

	it('commits typed notes to their own slide when another one comes up without a blur', async () => {
		const onCommit = vi.fn();
		const panel = createNotesPanel(document, createTranslator(), vi.fn(), onCommit);
		panel.update({ slide: buildSlide({ notes: 'Old' }), editable: true });
		const ta = textarea(panel.el);
		ta.value = 'Typed';
		ta.dispatchEvent(new Event('input'));
		panel.update({ slide: buildSlide({ id: 'slide-2', notes: 'Other' }), editable: true });
		expect(ta.value).toBe('Other');
		await Promise.resolve();
		expect(onCommit).toHaveBeenCalledExactlyOnceWith('Typed', expect.any(Array), 'slide-1');
	});

	it('offers a rich/plain mode toggle while editing', () => {
		const panel = createNotesPanel(document, createTranslator(), vi.fn(), vi.fn());
		panel.update({ slide: buildSlide({ notes: 'original' }), editable: true });
		const toggle = toolbarControl(panel.el, '.mode');
		expect(toggle).not.toBeNull();
		expect(richEditor(panel.el).hidden).toBeFalsy();

		toggle?.click();
		expect(textarea(panel.el).hidden).toBeFalsy();
	});

	it('exposes the full rich-text command set while editing', () => {
		const t = createTranslator();
		const panel = createNotesPanel(document, t, vi.fn(), vi.fn());
		panel.update({ slide: buildSlide({ notes: 'original' }), editable: true });

		for (const key of [
			'pptx.notes.bold',
			'pptx.notes.italic',
			'pptx.notes.underline',
			'pptx.notes.strikethrough',
			'pptx.notes.bulletList',
			'pptx.notes.numberedList',
			'pptx.notes.indent',
			'pptx.notes.outdent',
			'pptx.notes.insertLink',
		] as const) {
			expect(toolbarControl(panel.el, `[aria-label="${t(key)}"]`)).not.toBeNull();
		}
	});

	it('hides the toolbar when not editable and disables formatting in the plain editor', () => {
		const t = createTranslator();
		const panel = createNotesPanel(document, t, vi.fn(), vi.fn());
		const host = panel.el.querySelector<HTMLElement>('pptx-ui-notes-toolbar')!;
		panel.update({ slide: buildSlide({ notes: 'n' }), editable: false });
		expect(host.hidden).toBeTruthy();

		panel.update({ slide: buildSlide({ notes: 'n' }), editable: true });
		expect(host.hidden).toBeFalsy();
		const bold = () => toolbarControl(panel.el, `[aria-label="${t('pptx.notes.bold')}"]`)!;
		expect(bold().disabled).toBeFalsy();
		toolbarControl(panel.el, '.mode')!.click();
		expect(bold().disabled).toBeTruthy();
		expect(toolbarControl(panel.el, '.mode')!.textContent).toBe(t('pptx.notes.richEditor'));
	});

	it('commits an inline command and a typed list change from the live editor', () => {
		const onCommit = vi.fn();
		const exec = vi.fn(() => {
			const editor = richEditor(panel.el);
			editor.innerHTML = `<b>${editor.textContent}</b>`;
			return true;
		});
		document.execCommand = exec;
		const t = createTranslator();
		const panel = createNotesPanel(document, t, vi.fn(), onCommit);
		document.body.append(panel.el);
		panel.update({ slide: buildSlide({ notes: 'original' }), editable: true });
		toolbarControl(panel.el, `[aria-label="${t('pptx.notes.bold')}"]`)!.click();
		expect(exec).toHaveBeenCalledWith('bold');
		expect(onCommit).toHaveBeenCalledOnce();

		// Typed but not yet committed text must survive a paragraph command.
		richEditor(panel.el).innerHTML = '<p>typed text</p>';
		toolbarControl(panel.el, `[aria-label="${t('pptx.notes.bulletList')}"]`)!.click();
		expect(onCommit).toHaveBeenLastCalledWith(
			expect.stringContaining('typed text'),
			expect.any(Array),
			'slide-1',
		);
		panel.el.remove();
	});

	it('inserts a hyperlink from the shared popover instead of window.prompt', () => {
		const onCommit = vi.fn();
		const prompt = vi.fn();
		window.prompt = prompt;
		const panel = createNotesPanel(document, createTranslator(), vi.fn(), onCommit);
		document.body.append(panel.el);
		panel.update({ slide: buildSlide({ notes: 'original' }), editable: true });
		const editor = richEditor(panel.el);
		const range = document.createRange();
		range.selectNodeContents(editor);
		range.collapse(false);
		document.getSelection()?.removeAllRanges();
		document.getSelection()?.addRange(range);
		panel.el.querySelector('pptx-ui-notes-toolbar')!.dispatchEvent(
			new CustomEvent('notes-request', {
				detail: { kind: 'link', url: 'https://example.com', text: 'Docs' },
				bubbles: true,
			}),
		);
		expect(editor.querySelector('a')?.getAttribute('href')).toBe('https://example.com');
		expect(onCommit).toHaveBeenCalledOnce();
		expect(prompt).not.toHaveBeenCalled();
		panel.el.remove();
	});

	it('prints the current slide notes into a hidden iframe via the shared buildNotesPrintHtml builder', () => {
		// Happy DOM 21 disables iframe documents unless the test opts in.
		const settings = (window as unknown as HappyWindow).happyDOM.settings;
		const enabled = settings.enableIframePageLoading;
		settings.enableIframePageLoading = true;
		try {
			const t = createTranslator();
			const panel = createNotesPanel(document, t, vi.fn(), vi.fn());
			panel.update({
				slide: buildSlide({ notes: 'Remember the demo.', slideNumber: 3 }),
				editable: true,
			});

			const printButton = toolbarControl(panel.el, `[aria-label="${t('pptx.notes.printNotes')}"]`);
			expect(printButton).not.toBeNull();
			const framesBefore = document.body.querySelectorAll('iframe[aria-hidden="true"]').length;
			printButton?.click();

			const frames = document.body.querySelectorAll<HTMLIFrameElement>(
				'iframe[aria-hidden="true"]',
			);
			expect(frames).toHaveLength(framesBefore + 1);
			const frame = frames[frames.length - 1];
			expect(frame.contentDocument?.body.textContent).toContain('Remember the demo.');
			frame.remove();
		} finally {
			settings.enableIframePageLoading = enabled;
		}
	});

	it('prints notes through a window on iPadOS, where an iframe would print the parent page', () => {
		vi.stubGlobal('navigator', {
			userAgent:
				'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 Safari/605.1.15',
			maxTouchPoints: 5,
		});
		const write = vi.fn();
		const printWindow = {
			document: { open: vi.fn(), write, close: vi.fn(), readyState: 'loading' },
			addEventListener: vi.fn(),
			removeEventListener: vi.fn(),
			focus: vi.fn(),
			print: vi.fn(),
			close: vi.fn(),
		};
		const open = vi.spyOn(window, 'open').mockReturnValue(printWindow as unknown as Window);
		try {
			const t = createTranslator();
			const panel = createNotesPanel(document, t, vi.fn(), vi.fn());
			panel.update({
				slide: buildSlide({ notes: 'Tablet notes.', slideNumber: 1 }),
				editable: true,
			});
			const framesBefore = document.body.querySelectorAll('iframe[aria-hidden="true"]').length;
			toolbarControl(panel.el, `[aria-label="${t('pptx.notes.printNotes')}"]`)?.click();
			expect(open).toHaveBeenCalledOnce();
			expect(String(write.mock.calls[0]?.[0])).toContain('Tablet notes.');
			expect(document.body.querySelectorAll('iframe[aria-hidden="true"]')).toHaveLength(
				framesBefore,
			);
		} finally {
			vi.unstubAllGlobals();
			open.mockRestore();
		}
	});

	it('does nothing when the print button is clicked with no slide selected', () => {
		const t = createTranslator();
		const panel = createNotesPanel(document, t, vi.fn(), vi.fn());
		panel.update({ slide: undefined, editable: true });

		const printButton = toolbarControl(panel.el, `[aria-label="${t('pptx.notes.printNotes')}"]`);
		const framesBefore = document.body.querySelectorAll('iframe[aria-hidden="true"]').length;
		printButton?.click();

		expect(document.body.querySelectorAll('iframe[aria-hidden="true"]')).toHaveLength(framesBefore);
	});

	it('applies the notes-master level-0 font size to segments missing an explicit size', () => {
		const t = createTranslator();
		const notesStyle: PptxTextStyleLevels = { 0: { fontSize: 32 } };

		const styledPanel = createNotesPanel(document, t, vi.fn(), vi.fn());
		styledPanel.update({
			slide: buildSlide({ notes: 'Remember the demo.' }),
			editable: true,
			notesStyle,
		});
		// 32px master default -> 24pt inline style on the rich editor's run.
		expect(richEditor(styledPanel.el).innerHTML).toContain('font-size:32px');

		const unstyledPanel = createNotesPanel(document, t, vi.fn(), vi.fn());
		unstyledPanel.update({ slide: buildSlide({ notes: 'Remember the demo.' }), editable: true });
		expect(richEditor(unstyledPanel.el).innerHTML).not.toContain('font-size');
	});

	it('toggles expanded/collapsed state and fires onToggle from the header', () => {
		const onToggle = vi.fn();
		const t = createTranslator();
		const panel = createNotesPanel(document, t, onToggle, vi.fn());
		const body = panel.el.querySelector<HTMLElement>('.pptxv-notes-body');
		const header = panel.el.querySelector<HTMLButtonElement>('.pptxv-notes-header');
		expect(body?.hidden).toBeTruthy();

		panel.setExpanded(true);
		expect(body?.hidden).toBeFalsy();
		expect(header?.getAttribute('aria-expanded')).toBe('true');

		panel.setExpanded(false);
		expect(body?.hidden).toBeTruthy();

		header?.click();
		expect(onToggle).toHaveBeenCalledOnce();
	});
});

describe('createNotesPanel with an equation', () => {
	it('explains it below the field, which the field names', () => {
		const t = createTranslator();
		const panel = createNotesPanel(document, t, vi.fn(), vi.fn());
		const withEquation = buildSlide({
			notes: 'If [Equation]',
			notesSegments: [
				{ text: 'If ', style: {} },
				{ text: '[Equation]', style: {}, equationXml: { 'm:oMath': { 'm:r': { 'm:t': 'x' } } } },
			],
		});
		panel.update({ slide: withEquation, editable: true });
		const hint = panel.el.querySelector<HTMLElement>('.pptxv-notes-hint')!;
		expect(richEditor(panel.el).getAttribute('aria-describedby')).toBe(hint.id);
		expect(hint.textContent).toBe(t('pptx.notes.equationEditHint'));
		toolbarControl(panel.el, '.mode')?.click();
		expect(hint.textContent).toBe(t('pptx.notes.equationKeptHint'));
		panel.update({ slide: buildSlide({ notes: 'Plain' }), editable: true });
		expect(hint.hidden).toBe(true);
		expect(textarea(panel.el).hasAttribute('aria-describedby')).toBe(false);
	});
});
