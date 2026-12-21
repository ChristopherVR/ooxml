// @vitest-environment jsdom
import type { PptxElement, TextSegment } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { wholeTextStylePatch } from './inspector-helpers';
import { liveTextFormatPatch } from './live-text-format';
import { deferWhileComposing } from './inline-composition';
import { liveTextNeedsCommit, syncLiveText, trackLiveText } from './live-text-session';
import { seedPlainInlineText } from './inline-text-seed';
import { readEditableText } from './inline-text-extract';

const box = (...textSegments: TextSegment[]) =>
	({
		type: 'text',
		id: 'box',
		x: 0,
		y: 0,
		width: 200,
		height: 80,
		text: textSegments.map((segment) => segment.text).join(''),
		textStyle: { fontSize: 24 },
		textSegments,
	}) as PptxElement & { textSegments: TextSegment[] };

function open(element: ReturnType<typeof box>): HTMLElement {
	const surface = document.createElement('div');
	surface.dataset.inlineEditor = '';
	surface.contentEditable = 'true';
	document.body.append(surface);
	seedPlainInlineText(surface, element.textSegments, '', element.textStyle);
	trackLiveText(surface, element);
	return surface;
}

const lastText = (surface: HTMLElement) =>
	surface.querySelector('[data-seg-idx]:last-child')!.lastChild as Text;

/** Bold, as a binding writes it: the patch goes to the model, and the model comes back. */
function bold(surface: HTMLElement, element: ReturnType<typeof box>): ReturnType<typeof box> {
	const patch = liveTextFormatPatch(element, wholeTextStylePatch(element, { bold: true }));
	const next = { ...element, ...patch } as ReturnType<typeof box>;
	syncLiveText(surface, next);
	return next;
}

afterEach(() => {
	document.body.replaceChildren();
	window.getSelection()?.removeAllRanges();
});

const PARAGRAPH: TextSegment = { text: '\n', style: {}, isParagraphBreak: true };

describe('liveTextNeedsCommit', () => {
	it.each([
		['one run', box({ text: 'Item', style: {} })],
		['paragraphs', box({ text: 'One', style: {} }, PARAGRAPH, { text: 'Two', style: {} })],
		['a field', box({ text: 'Page ', style: {} }, { text: '3', style: {}, fieldType: 'slidenum' })],
	])('writes a deletion back to the text at opening, of %s', (_name, element) => {
		const surface = open(element);
		const opened = readEditableText(surface);
		expect(liveTextNeedsCommit(surface, element, opened)).toBe(false);
		lastText(surface).appendData(' typed');
		const model = bold(surface, element);
		expect(model).toMatchObject({ text: `${opened} typed` });
		expect(liveTextNeedsCommit(surface, model, readEditableText(surface))).toBe(false);
		const typed = lastText(surface);
		typed.deleteData(typed.length - 6, 6);
		expect(readEditableText(surface)).toBe(opened);
		expect(liveTextNeedsCommit(surface, model, opened)).toBe(true);
	});
});

describe('syncLiveText', () => {
	it('keeps its hands off its own format and off a repeated or late model', () => {
		const element = box({ text: 'Item', style: {} });
		const surface = open(element);
		lastText(surface).appendData(' typed');
		const patch = liveTextFormatPatch(element, wholeTextStylePatch(element, { bold: true }));
		const shown = lastText(surface);
		syncLiveText(surface, element);
		syncLiveText(surface, { ...element, ...patch } as PptxElement);
		expect(lastText(surface)).toBe(shown);
		expect(surface.textContent).toBe('Item typed');
	});

	it('shows an undone edit and reports the new text', () => {
		const element = box({ text: 'Item', style: {} });
		const surface = open(element);
		lastText(surface).appendData(' typed');
		bold(surface, element);
		const heard = vi.fn();
		surface.addEventListener('input', heard);
		syncLiveText(surface, element);
		expect(surface.textContent).toBe('Item');
		expect(lastText(surface).parentElement!.style.fontWeight).not.toBe('bold');
		expect(heard).toHaveBeenCalledOnce();
	});

	it('shows an undo that came before the format was reported', async () => {
		const element = box({ text: 'Item', style: {} });
		const surface = open(element);
		lastText(surface).appendData(' typed');
		liveTextFormatPatch(element, wholeTextStylePatch(element, { bold: true }));
		await Promise.resolve();
		syncLiveText(surface, element);
		expect(surface.textContent).toBe('Item');
	});

	it('puts formatting from elsewhere on the text being typed, at the same caret', () => {
		const element = box({ text: 'Item', style: {} });
		const surface = open(element);
		lastText(surface).appendData(' typed');
		window.getSelection()!.collapse(lastText(surface), 6);
		syncLiveText(surface, box({ text: 'Item', style: { italic: true } }));
		expect(surface.textContent).toBe('Item typed');
		expect(lastText(surface).parentElement!.style.fontStyle).toBe('italic');
		expect(window.getSelection()!.anchorOffset).toBe(6);
	});
});

describe('an IME composition', () => {
	it('holds a format and a model change back until it has ended', async () => {
		const element = box({ text: 'Item', style: {} });
		const surface = open(element);
		const run = vi.fn();
		expect(deferWhileComposing(() => 'box', run)).toBe(false);
		surface.dispatchEvent(new CompositionEvent('compositionstart'));
		expect(deferWhileComposing(() => 'box', run)).toBe(true);
		const composing = lastText(surface);
		composing.appendData('か');
		syncLiveText(surface, box({ text: 'Item', style: { italic: true } }));
		expect(lastText(surface)).toBe(composing);
		surface.dispatchEvent(new CompositionEvent('compositionend'));
		expect(run).not.toHaveBeenCalled();
		await vi.waitFor(() => expect(run).toHaveBeenCalledOnce());
		expect(surface.textContent).toBe('Itemか');
		expect(lastText(surface).parentElement!.style.fontStyle).toBe('italic');
	});

	it.each([
		['another element is selected', (_surface: HTMLElement) => 'other'],
		[
			'the editor has closed',
			(surface: HTMLElement) => {
				surface.remove();
				return 'box';
			},
		],
	])('drops a held format when %s by the end', async (_name, change) => {
		const surface = open(box({ text: 'Item', style: {} }));
		let selected = 'box';
		const held = vi.fn();
		surface.dispatchEvent(new CompositionEvent('compositionstart'));
		expect(deferWhileComposing(() => selected, held)).toBe(true);
		const last = vi.fn();
		surface.dispatchEvent(new CompositionEvent('compositionend'));
		selected = change(surface);
		setTimeout(last);
		await vi.waitFor(() => expect(last).toHaveBeenCalledOnce());
		expect(held).not.toHaveBeenCalled();
	});

	it('leaves a closed editor alone when the model changed while it composed', async () => {
		const surface = open(box({ text: 'Item', style: {} }));
		const mirrored = vi.fn();
		surface.addEventListener('input', mirrored);
		surface.dispatchEvent(new CompositionEvent('compositionstart'));
		syncLiveText(surface, box({ text: 'Changed elsewhere', style: {} }));
		surface.dispatchEvent(new CompositionEvent('compositionend'));
		surface.remove();
		const last = vi.fn();
		setTimeout(last);
		await vi.waitFor(() => expect(last).toHaveBeenCalledOnce());
		expect(mirrored).not.toHaveBeenCalled();
		expect(surface.textContent).toBe('Item');
	});
});
