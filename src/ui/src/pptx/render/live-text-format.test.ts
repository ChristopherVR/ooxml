// @vitest-environment jsdom
import type { PptxElement, TextSegment } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it } from 'vitest';

import { seedPlainInlineText } from './inline-text-seed';
import { formatEditPatch } from './inspector/format-fan-out';
import { textFontSizePatch, wholeTextStylePatch } from './inspector-helpers';
import {
	elementAtLiveSelection,
	liveTextFormatPatch,
	selectionFromTextRange,
} from './live-text-format';
import { textStyleFlagsOf } from './selection-format-state';

function box(textSegments: TextSegment[]): PptxElement {
	return {
		type: 'text',
		id: 'box',
		x: 0,
		y: 0,
		width: 200,
		height: 80,
		text: textSegments.map((segment) => segment.text).join(''),
		textStyle: { fontSize: 24 },
		textSegments,
	};
}

/** Open a plain editor on `element`, then type ` typed` at the end of it. */
function openAndType(element: PptxElement): HTMLElement {
	const surface = document.createElement('div');
	surface.dataset.inlineEditor = '';
	surface.contentEditable = 'true';
	document.body.append(surface);
	if (hasTextProperties(element)) {
		seedPlainInlineText(surface, element.textSegments, element.text ?? '', element.textStyle);
	}
	const last = surface.querySelector('[data-seg-idx]:last-child')!.firstChild as Text;
	last.appendData(' typed');
	return surface;
}

/** Select the characters `start`..`end` of the text of `surface`. */
function select(surface: HTMLElement, start: number, end: number): void {
	const range = document.createRange();
	const walker = document.createTreeWalker(surface, NodeFilter.SHOW_TEXT);
	let position = 0;
	for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
		if (start >= position && start <= position + node.length) {
			range.setStart(node, start - position);
		}
		if (end > position && end <= position + node.length) {
			range.setEnd(node, end - position);
		}
		position += node.length;
	}
	const selection = window.getSelection()!;
	selection.removeAllRanges();
	selection.addRange(range);
}

const runs = (element: Partial<PptxElement>) =>
	(element as { textSegments: TextSegment[] }).textSegments.map((segment) => [
		segment.text,
		segment.style?.bold,
	]);

afterEach(() => {
	window.getSelection()?.removeAllRanges();
	document.body.replaceChildren();
});

describe('liveTextFormatPatch', () => {
	it('keeps the patch when no editor is open', () => {
		const patch = wholeTextStylePatch(box([{ text: 'Item', style: {} }]), { bold: true });
		expect(liveTextFormatPatch(box([{ text: 'Item', style: {} }]), patch)).toBe(patch);
	});

	it.each([
		['a run format', (el: PptxElement) => wholeTextStylePatch(el, { bold: true })],
		['a Format pane edit', (el: PptxElement) => formatEditPatch(el, { textStyle: { bold: true } })],
		['a font size', (el: PptxElement) => textFontSizePatch(el, 48)],
		['a copied patch', (el: PptxElement) => ({ ...wholeTextStylePatch(el, { bold: true }) })],
	])('makes %s over the typed text, not the text in the model', (_name, build) => {
		const element = box([{ text: 'Item', style: {} }]);
		openAndType(element);
		const patch = liveTextFormatPatch(element, build(element));
		expect(patch).toMatchObject({ text: 'Item typed' });
		expect(runs(patch).map(([text]) => text)).toEqual(['Item typed']);
	});

	it('formats only the selected characters and shows them in the editor', () => {
		const element = box([{ text: 'Item', style: {} }]);
		const surface = openAndType(element);
		select(surface, 5, 10);
		const patch = liveTextFormatPatch(element, wholeTextStylePatch(element, { bold: true }));
		expect(runs(patch)).toEqual([
			['Item ', undefined],
			['typed', true],
		]);
		expect(surface.textContent).toBe('Item typed');
		expect(surface.querySelectorAll('[data-seg-idx]')).toHaveLength(2);
		expect(window.getSelection()?.toString()).toBe('typed');
		// The same range reads as bold now, so a second Bold turns it off again.
		const formatted = { ...element, ...patch } as PptxElement;
		expect(textStyleFlagsOf(elementAtLiveSelection(formatted)).bold).toBe('on');
		expect(textStyleFlagsOf(formatted).bold).toBe('mixed');
	});

	it('aligns the selected paragraph and keeps what a split paragraph declared', () => {
		const element = box([
			{ text: 'One', style: {}, paragraphProperties: { align: 'left' } },
			{ text: '\n', style: {}, isParagraphBreak: true },
			{ text: 'Two', style: {}, paragraphProperties: { align: 'left' } },
		]);
		const surface = document.createElement('div');
		surface.dataset.inlineEditor = '';
		document.body.append(surface);
		seedPlainInlineText(surface, (element as { textSegments: TextSegment[] }).textSegments, '');
		select(surface, 5, 6);
		const aligned = liveTextFormatPatch(element, wholeTextStylePatch(element, { align: 'center' }));
		const bold = liveTextFormatPatch(element, wholeTextStylePatch(element, { bold: true }));
		const own = (patch: Partial<PptxElement>) =>
			(patch as { textSegments: TextSegment[] }).textSegments.map(
				(segment) => segment.paragraphProperties?.align,
			);
		expect(own(aligned)).toEqual(['left', undefined, 'center']);
		expect(own(bold)).toEqual(['left', undefined, 'left', undefined, undefined]);
	});

	it('leaves the shape part of a patch alone', () => {
		const element = box([{ text: 'Item', style: {} }]);
		openAndType(element);
		const patch = { ...wholeTextStylePatch(element, { bold: true }), x: 12 };
		expect(liveTextFormatPatch(element, patch)).toMatchObject({ x: 12, text: 'Item typed' });
		const moved = { x: 3 } as Partial<PptxElement>;
		expect(liveTextFormatPatch(element, moved)).toBe(moved);
	});
});

describe('selectionFromTextRange', () => {
	it('counts characters across markers and paragraph breaks', () => {
		const segments: TextSegment[] = [
			{ text: 'One', style: {} },
			{ text: '\n', style: {}, isParagraphBreak: true },
			{ text: 'Two', style: {} },
		];
		expect(selectionFromTextRange(segments, 1, 6)).toEqual({
			startSegIdx: 0,
			startOffset: 1,
			endSegIdx: 2,
			endOffset: 2,
		});
		expect(selectionFromTextRange(segments, 2, 2)).toBeNull();
	});
});
