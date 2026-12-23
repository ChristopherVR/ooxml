// @vitest-environment jsdom
// @vitest-fresh-modules: the held paragraphs follow the page through listeners installed once per
// module instance, and a shared worker removes document listeners between files.
import type { PptxElement, PptxElementWithText, TextSegment } from 'ooxml-core/pptx';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { areHeldParagraphsLost, heldParagraphs } from './held-paragraphs';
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

/** `element` with this text, as somebody else changed it. */
const withLines = (element: Box, lines: readonly string[]): Box => ({
	...element,
	text: lines.join('\n'),
	textSegments: lines.flatMap((text, index) => [
		...(index > 0 ? [{ text: '\n', style: {}, isParagraphBreak: true }] : []),
		{ text, style: {} },
	]),
});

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

	it('belong to one element', () => {
		createLiveParagraphs();
		const element = box();
		leaveForPane(element);
		expect(heldParagraphs(element)).toEqual({ first: 2, last: 3 });
		expect(heldParagraphs({ ...element, id: 'other' })).toBeUndefined();
		expect(areHeldParagraphsLost({ ...element, id: 'other' })).toBe(false);
	});

	it('stay the same ones when somebody else types, adds or deletes around them', () => {
		createLiveParagraphs();
		const element = box();
		leaveForPane(element);
		heldParagraphs(element);
		for (const [lines, expected] of [
			[
				['Changed by somebody else', 'Two', 'Three'],
				[undefined, 8, undefined],
			],
			[
				['New', 'Changed by somebody else', 'Two', 'Three'],
				[undefined, undefined, 8, undefined],
			],
			[
				['Two and more', 'Three'],
				[8, undefined],
			],
		] as const) {
			// The last step comes in two, as a deletion and typing by two people do.
			if (lines[0] === 'Two and more') heldParagraphs(withLines(element, ['Two', 'Three']));
			expect(spacings(spaceBefore(withLines(element, lines), 8))).toEqual(expected);
		}
	});

	it('take a value with them when they are gone, and leave the rest of the box alone', () => {
		const element = box();
		const live = createLiveParagraphs();
		leaveForPane(element);
		live.style(element);
		const without = withLines(element, ['One', 'Three']);
		expect(heldParagraphs(without)).toBeUndefined();
		expect(areHeldParagraphsLost(without)).toBe(true);
		// A value can come key by key.
		expect(spaceBefore(without, 1)).toEqual({});
		expect(spaceBefore(without, 12)).toEqual({});
		const both = formatEditPatch(without, {
			textStyle: { bold: true, paragraphSpacingBefore: 8 },
		});
		const patch = liveTextFormatPatch(without, both) as Box;
		expect(spacings(patch)).toEqual([undefined, undefined]);
		expect(patch.textSegments![0]!.style.bold).toBe(true);
		// An undo of the deletion brings them back.
		expect(heldParagraphs(element)).toEqual({ first: 2, last: 3 });
	});

	it('are gone with all of the text', () => {
		createLiveParagraphs();
		const element = box();
		leaveForPane(element);
		heldParagraphs(element);
		expect(spaceBefore({ ...element, text: '', textSegments: [] } as Box, 8)).toEqual({});
	});

	it('that are lost are let go by the next field, not by the one with the value', () => {
		createLiveParagraphs();
		const element = box();
		leaveForPane(element);
		field.focus();
		const without = withLines(element, ['One', 'Three']);
		heldParagraphs(element);
		heldParagraphs(without);
		press(field);
		field.click();
		expect(spaceBefore(without, 8)).toEqual({});
		const next = field.parentElement!.appendChild(document.createElement('input'));
		press(next);
		next.focus();
		expect(spaceBefore(without, 8).textStyle?.paragraphSpacingBefore).toBe(8);
	});

	it('that are lost are let go by a button that takes no focus, after the field wrote its value', () => {
		createLiveParagraphs();
		const element = box();
		leaveForPane(element);
		field.focus();
		const without = withLines(element, ['One', 'Three']);
		heldParagraphs(element);
		heldParagraphs(without);
		let written: Box | undefined;
		field.addEventListener('blur', () => (written = spaceBefore(without, 8)));
		const button = document.body.appendChild(document.createElement('button'));
		let clicked: Box | undefined;
		button.addEventListener('click', () => (clicked = spaceBefore(without, 4)));
		press(button);
		button.click();
		expect(written).toEqual({});
		expect(clicked!.textStyle?.paragraphSpacingBefore).toBe(4);
	});

	it('that are lost stay so for the step buttons of the field itself', () => {
		createLiveParagraphs();
		const element = box();
		leaveForPane(element);
		const without = withLines(element, ['One', 'Three']);
		heldParagraphs(element);
		heldParagraphs(without);
		const host = field.parentElement!.appendChild(document.createElement('div'));
		host.attachShadow({ mode: 'open' }).innerHTML = '<input><button></button>';
		const [input, button] = host.shadowRoot!.children as unknown as HTMLElement[];
		// Focused in the press that left the text, as the first field one goes to is.
		input!.focus();
		press(button!);
		button!.click();
		expect(spaceBefore(without, 8)).toEqual({});
	});

	it('are kept while the text that is closing is not in the model yet', () => {
		createLiveParagraphs();
		const element = box();
		leaveForPane(withLines(element, ['One', 'New', 'Two', 'Three']));
		const typed = withLines(element, ['One', 'New', 'Two', 'Three']);
		expect(heldParagraphs(typed)).toEqual({ first: 4, last: 5 });
		heldParagraphs({ ...element, text: 'Before', textSegments: [{ text: 'Before', style: {} }] });
		field.focus();
		expect(heldParagraphs(typed)).toEqual({ first: 4, last: 5 });
	});

	it('get the value a field still holds when the slide is pressed, before the press acts', () => {
		createLiveParagraphs();
		const element = box();
		leaveForPane(element);
		const order: string[] = [];
		let patch: Box | undefined;
		// A browser fires `change` as the focus leaves an edited field; jsdom does not.
		field.addEventListener('blur', () => {
			order.push('written');
			patch = spaceBefore(element, 8);
		});
		const noted = () => order.push('noted');
		document.body.addEventListener('pointerdown', noted, { capture: true, once: true });
		viewport.addEventListener('pointerdown', () => order.push('acted'), { once: true });
		field.focus();
		press(viewport.appendChild(document.createElement('span')));
		expect(order).toEqual(['noted', 'written', 'acted']);
		expect(spacings(patch!)).toEqual([undefined, 8, undefined]);
		expect(document.activeElement).not.toBe(field);
		expect(heldParagraphs(element)).toBeUndefined();
	});

	it('are let go by a key in the text, which a press on the pane left the focus in', () => {
		createLiveParagraphs();
		const element = box();
		const surface = open();
		seedPlainInlineText(surface, element.textSegments, element.text ?? '', element.textStyle);
		caretIn(surface, 'Two');
		press(field.parentElement!);
		expect(heldParagraphs(element)).toBeDefined();
		surface.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
		window.getSelection()!.removeAllRanges();
		surface.remove();
		expect(heldParagraphs(element)).toBeUndefined();
	});

	it('are let go when the keyboard moves the focus from the pane to the slide', () => {
		createLiveParagraphs();
		const element = box();
		leaveForPane(element);
		// The viewer itself can put the focus on the slide as the edit ends.
		viewport.focus();
		expect(heldParagraphs(element)).toBeDefined();
		field.focus();
		field.dispatchEvent(new KeyboardEvent('keydown', { key: 'F6', bubbles: true }));
		expect(heldParagraphs(element)).toBeDefined();
		viewport.focus();
		expect(heldParagraphs(element)).toBeUndefined();
	});
});
