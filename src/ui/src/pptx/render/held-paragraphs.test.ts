// @vitest-environment jsdom
import type { PptxElement, PptxElementWithText, TextSegment } from 'ooxml-core/pptx';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { heldParagraphs } from './held-paragraphs';
import { attachInlineListController } from './inline-list-controller';
import { initializeInlineListDom } from './inline-list-dom';
import { createInlineListSeed } from './inline-list-seed';
import { seedPlainInlineText } from './inline-text-seed';
import { formatEditPatch } from './inspector/format-fan-out';
import { createLiveParagraphs } from './live-paragraph-state';
import { liveTextFormatPatch } from './live-text-format';

type Box = PptxElement & PptxElementWithText;

const words = ['One', 'Two', 'Three'];
const box = (extra: Partial<Box> = {}, run: Partial<TextSegment> = {}) =>
	({
		type: 'text',
		id: 'box',
		x: 0,
		y: 0,
		width: 200,
		height: 80,
		text: words.join('\n'),
		textStyle: {},
		textSegments: words.flatMap((text, index) => [
			...(index > 0 ? [{ text: '\n', style: {}, isParagraphBreak: true }] : []),
			{ text, style: {}, ...run },
		]),
		...extra,
	}) as Box;

let field: HTMLInputElement;
let viewport: HTMLElement;
beforeEach(() => {
	document.body.innerHTML =
		'<div data-pptx-viewport tabindex="0"></div><div data-pptx-inspector><input></div>';
	field = document.querySelector('input')!;
	viewport = document.querySelector('[data-pptx-viewport]')!;
});
afterEach(() => {
	press(viewport);
	window.getSelection()?.removeAllRanges();
	document.body.replaceChildren();
});

const press = (target: Element) =>
	target.dispatchEvent(new Event('pointerdown', { bubbles: true, composed: true }));

function caretIn(surface: HTMLElement, word: string): void {
	const walker = document.createTreeWalker(surface, NodeFilter.SHOW_TEXT);
	let node = walker.nextNode();
	while (node && (node as Text).data !== word) {
		node = walker.nextNode();
	}
	window.getSelection()!.collapse(node, 1);
}

function open(): HTMLElement {
	const surface = document.createElement('div');
	surface.dataset.inlineEditor = '';
	surface.tabIndex = 0;
	viewport.append(surface);
	return surface;
}

/** Edit `element` with the caret in "Two", then click into the pane, which ends the edit. */
function leaveForPane(element: Box): void {
	const surface = open();
	seedPlainInlineText(surface, element.textSegments, element.text ?? '', element.textStyle);
	caretIn(surface, 'Two');
	press(field);
	window.getSelection()!.removeAllRanges();
	surface.remove();
}

const spaceBefore = (element: Box, value: number) =>
	liveTextFormatPatch(
		element,
		formatEditPatch(element, { textStyle: { paragraphSpacingBefore: value } }),
	) as Box;
const spacings = (patch: Box) =>
	patch.textSegments
		?.filter((segment) => !segment.isParagraphBreak)
		.map((segment) => segment.paragraphProperties?.paragraphSpacingBefore);

describe('paragraphs held for the Format pane', () => {
	it('are the ones a paragraph field shows and changes, more than once', () => {
		const element = box();
		element.textSegments![2]!.paragraphProperties = { align: 'center' };
		const live = createLiveParagraphs();
		leaveForPane(element);
		expect(live.style(element)?.align).toBe('center');
		const patch = spaceBefore(element, 8);
		expect(spacings(patch)).toEqual([undefined, 8, undefined]);
		expect(patch).not.toHaveProperty('text');
		const next = { ...element, ...patch } as Box;
		expect(live.style(next)?.paragraphSpacingBefore).toBe(8);
		expect(spacings(spaceBefore(next, 12))).toEqual([undefined, 12, undefined]);
	});

	it('are held for a list as well', () => {
		createLiveParagraphs();
		const element = box({}, { bulletInfo: { char: '•' } });
		const surface = open();
		const seed = createInlineListSeed(element)!;
		initializeInlineListDom(surface, seed);
		const controller = attachInlineListController(surface, seed);
		caretIn(surface, 'Two');
		press(field);
		controller.dispose();
		window.getSelection()!.removeAllRanges();
		surface.remove();
		expect(spacings(spaceBefore(element, 8))).toEqual([undefined, 8, undefined]);
	});

	it('leave the other formats to the whole text', () => {
		createLiveParagraphs();
		const element = box();
		leaveForPane(element);
		const patch = liveTextFormatPatch(
			element,
			formatEditPatch(element, { textStyle: { bold: true } }),
		) as Box;
		const texts = patch.textSegments!.filter((segment) => !segment.isParagraphBreak);
		expect(texts.map((segment) => segment.style?.bold)).toEqual([true, true, true]);
	});

	it('are let go on the slide, and the controls hear of it', () => {
		const element = box();
		const live = createLiveParagraphs();
		leaveForPane(element);
		const style = live.style(element);
		const changed = vi.fn();
		const stop = live.subscribe(changed);
		element.textSegments![0]!.paragraphProperties = { align: 'right' };
		press(viewport);
		expect(changed).toHaveBeenCalledOnce();
		expect(live.style(element)).not.toBe(style);
		expect(heldParagraphs(element)).toBeUndefined();
		stop();
	});

	it('belong to one element with the text it had', () => {
		createLiveParagraphs();
		const element = box();
		leaveForPane(element);
		expect(heldParagraphs(element)).toEqual({ first: 2, last: 3 });
		expect(heldParagraphs({ ...element, id: 'other' })).toBeUndefined();
		const segments = structuredClone(element.textSegments!);
		segments[0]!.text = 'Changed by somebody else';
		expect(heldParagraphs({ ...element, textSegments: segments })).toBeUndefined();
		expect(heldParagraphs(element)).toBeDefined();
	});
});
