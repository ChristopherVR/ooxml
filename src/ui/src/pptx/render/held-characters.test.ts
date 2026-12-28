// @vitest-environment jsdom
// @vitest-fresh-modules: see held-paragraphs.test.ts
import type { PptxElement, PptxElementWithText, TextSegment, TextStyle } from 'ooxml-core/pptx';
import { followCharacters } from 'ooxml-core/pptx/editor/render/held-text-range';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { heldCharacters } from './held-paragraphs';
import { attachInlineListController } from './inline-list-controller';
import { initializeInlineListDom } from './inline-list-dom';
import { createInlineListSeed } from './inline-list-seed';
import { seedPlainInlineText } from './inline-text-seed';
import { formatEditPatch } from './inspector/format-fan-out';
import { createLiveCharacters, textColorAtHeldSelection } from './live-character-state';
import { createLiveColorInput } from './live-color-input';
import { homeFontAtLiveSelection } from './live-font-state';
import { elementAtLiveSelection, liveTextFormatPatch } from './live-text-format';

type Box = PptxElement & PptxElementWithText;

/** A box with one run a line. */
const box = (lines: readonly string[], run: Partial<TextSegment> = {}): Box =>
	({
		type: 'text',
		id: 'box',
		x: 0,
		y: 0,
		width: 200,
		height: 80,
		text: lines.join('\n'),
		textStyle: { color: '#111111' },
		textSegments: lines.flatMap((text, index) => [
			...(index > 0 ? [{ text: '\n', style: {}, isParagraphBreak: true }] : []),
			{ text, style: {}, ...run },
		]),
	}) as Box;
const LINES = ['A title here', 'the last line'];

let field: HTMLInputElement;
let viewport: HTMLElement;
beforeEach(() => {
	document.body.innerHTML =
		'<div data-pptx-viewport tabindex="0"></div><div data-pptx-inspector><input></div>';
	field = document.querySelector('input')!;
	viewport = document.querySelector('[data-pptx-viewport]')!;
	createLiveCharacters();
});
afterEach(() => {
	press(viewport);
	window.getSelection()?.removeAllRanges();
	document.body.replaceChildren();
});

const press = (target: Element) =>
	target.dispatchEvent(new Event('pointerdown', { bubbles: true, composed: true }));

function selectIn(surface: HTMLElement, words: string): void {
	const walker = document.createTreeWalker(surface, NodeFilter.SHOW_TEXT);
	for (let node = walker.nextNode(); node; node = walker.nextNode()) {
		const at = (node as Text).data.indexOf(words);
		if (at >= 0) {
			window.getSelection()!.setBaseAndExtent(node, at, node, at + words.length);
			return;
		}
	}
	throw new Error(`"${words}" is not in the editor`);
}

/** Select `words` in the text of `element`, then click into the pane, which ends the edit. */
function leaveForPane(element: Box, words: string): void {
	const surface = document.createElement('div');
	surface.dataset.inlineEditor = '';
	viewport.append(surface);
	seedPlainInlineText(surface, element.textSegments, element.text ?? '', element.textStyle);
	selectIn(surface, words);
	press(field);
	window.getSelection()!.removeAllRanges();
	surface.remove();
}

const format = (element: Box, textStyle: Partial<TextStyle>): Box => ({
	...element,
	...liveTextFormatPatch(element, formatEditPatch(element, { textStyle })),
});
/** The texts of the runs that have `key`, with its value. */
const runsWith = (element: Box, key: keyof TextStyle) =>
	element
		.textSegments!.filter((segment) => segment.text !== '\n' && segment.style?.[key] !== undefined)
		.map((segment) => [segment.text, segment.style[key]]);
/** `element` with `text`, as somebody else changed it. */
const withText = (element: Box, text: string): Box => ({
	...box(text.split('\n')),
	id: element.id,
});

describe('characters held for the Format pane', () => {
	it('are the ones a character field changes, more than once', () => {
		const element = box(LINES);
		leaveForPane(element, 'title');
		const larger = format(element, { fontSize: 40 });
		expect(runsWith(larger, 'fontSize')).toEqual([['title', 40]]);
		expect(larger.text).toBe(element.text);
		const red = format(larger, { color: '#ff0000', colorRef: undefined });
		expect(runsWith(red, 'color')).toEqual([['title', '#ff0000']]);
		expect(red.textStyle?.color).toBe('#111111');
		// A paragraph field still changes the whole paragraph.
		const spaced = format(red, { paragraphSpacingBefore: 8 });
		expect(
			spaced.textSegments!.map((segment) => segment.paragraphProperties?.paragraphSpacingBefore),
		).toEqual([8, ...spaced.textSegments!.slice(1).map(() => undefined)]);
		expect(runsWith(spaced, 'fontSize')).toEqual([['title', 40]]);
	});

	it('are held for a list as well', () => {
		const element = box(LINES, { bulletInfo: { char: '•' } });
		const surface = document.createElement('div');
		surface.dataset.inlineEditor = '';
		viewport.append(surface);
		const seed = createInlineListSeed(element)!;
		initializeInlineListDom(surface, seed);
		const controller = attachInlineListController(surface, seed);
		selectIn(surface, 'last');
		press(field);
		controller.dispose();
		window.getSelection()!.removeAllRanges();
		surface.remove();
		expect(runsWith(format(element, { bold: true }), 'bold')).toEqual([['last', true]]);
	});

	it('are what the pane and the Home tab show, and they hear when it changes', () => {
		const live = createLiveCharacters();
		const element = box(LINES);
		leaveForPane(element, 'title');
		const larger = format(element, { fontSize: 32, color: '#ff0000' });
		expect(live.style(larger)).toMatchObject({ fontSize: 32, color: '#ff0000' });
		expect(textColorAtHeldSelection(larger)).toBe('#ff0000');
		expect(homeFontAtLiveSelection({ element: larger }).fontSize).toBe(24);
		expect(elementAtLiveSelection(larger).textStyle?.fontSize).toBe(32);
		const changed = vi.fn();
		const stop = live.subscribe(changed);
		press(viewport);
		expect(changed).toHaveBeenCalledOnce();
		expect(live.style(larger)).toBe(larger.textStyle);
		expect(runsWith(format(element, { bold: true }), 'bold')).toHaveLength(2);
		stop();
	});

	it('leave a caret with the whole box, as before', () => {
		const element = box(LINES);
		leaveForPane(element, '');
		expect(heldCharacters(element)).toBeUndefined();
		expect(runsWith(format(element, { bold: true }), 'bold')).toHaveLength(2);
	});

	it('take a value with them when somebody else changed them', () => {
		const element = box(LINES);
		leaveForPane(element, 'title');
		format(element, { bold: true });
		expect(
			runsWith(
				format(withText(element, 'New! A title here\nthe last line'), { bold: true }),
				'bold',
			),
		).toEqual([['title', true]]);
		const changed = withText(element, 'New! A tiXtle here\nthe last line');
		expect(format(changed, { bold: true })).toEqual(changed);
		// The box still takes what is the box's, and the paragraph what is the paragraph's.
		expect(format(changed, { bold: true, vAlign: 'middle' }).textStyle?.vAlign).toBe('middle');
		// The next field is about the box again; its paragraph fields are not.
		const next = field.parentElement!.appendChild(document.createElement('input'));
		press(next);
		next.focus();
		expect(runsWith(format(changed, { bold: true }), 'bold')).toHaveLength(2);
		expect(
			format(changed, { paragraphSpacingBefore: 8 }).textSegments!.map(
				(segment) => segment.paragraphProperties?.paragraphSpacingBefore,
			),
		).toEqual([8, undefined, undefined]);
	});

	it('show each shade of a dragged colour, and get the settled one once', () => {
		const original = box(LINES);
		let element = original;
		leaveForPane(element, 'title');
		const shades: unknown[] = [];
		const preview = vi.fn((patch: Partial<PptxElement>) => {
			element = { ...element, ...patch } as Box;
			shades.push(runsWith(element, 'color'));
		});
		let committedFrom: Box | undefined;
		const commit = vi.fn((patch: Partial<PptxElement>) => {
			committedFrom = element;
			element = { ...element, ...liveTextFormatPatch(element, patch) } as Box;
		});
		const input = createLiveColorInput<Box, Partial<PptxElement>>({
			read: () => ({ key: 'box', color: textColorAtHeldSelection(element), value: element }),
			patch: (value, hex) => formatEditPatch(value, { textStyle: { color: hex } }),
			lookup: () => element,
			preview,
			commit,
			remember: () => {},
		});
		input.input('#00ff00');
		input.input('#0000ff');
		expect(shades).toEqual([[['title', '#00ff00']], [['title', '#0000ff']]]);
		expect(element.textStyle).toEqual(original.textStyle);
		input.change('#0000ff');
		input.blur('#0000ff');
		expect(commit).toHaveBeenCalledOnce();
		// The undo step starts from the runs as they were before the drag.
		expect(committedFrom!.textSegments).toEqual(original.textSegments);
		expect(runsWith(element, 'color')).toEqual([['title', '#0000ff']]);
	});

	it('leave the runs as they were when the drag ends where it started', () => {
		const original = box(LINES);
		let element = original;
		leaveForPane(element, 'title');
		const commit = vi.fn();
		const input = createLiveColorInput<Box, Partial<PptxElement>>({
			read: () => ({ key: 'box', color: textColorAtHeldSelection(element), value: element }),
			patch: (value, hex) => formatEditPatch(value, { textStyle: { color: hex } }),
			lookup: () => element,
			preview: (patch) => {
				element = { ...element, ...patch } as Box;
			},
			commit,
			remember: () => {},
		});
		input.input('#00ff00');
		input.blur('#111111');
		expect(commit).not.toHaveBeenCalled();
		expect(element.textSegments).toEqual(original.textSegments);
	});
});

describe('followCharacters', () => {
	const TEXT = 'one two one\nthree';
	const at = (text: string, start: number, end: number, after: string) => {
		const range = followCharacters(text, after, { start, end });
		return range && [range.start, after.slice(range.start, range.end)];
	};

	it.each([
		['typing before them', 'one and two one\nthree', [8, 'two']],
		['typing after them', 'one two and one\nthree', [4, 'two']],
		['a line added above', 'new\none two one\nthree', [8, 'two']],
		['changes above and below', 'new\none two one\nthree four', [8, 'two']],
	] as const)('finds them past %s', (_, after, expected) => {
		expect(at(TEXT, 4, 7, after)).toEqual(expected);
	});

	it.each([
		['typing in them', 'one tWo one\nthree'],
		['them gone', 'one one\nthree'],
		['the line gone', 'three'],
		['the text gone', ''],
	])('does not find them after %s', (_, after) => {
		expect(at(TEXT, 4, 7, after)).toBeUndefined();
	});

	it('does not guess which of two equal words is left', () => {
		expect(at('one one', 4, 7, 'one')).toBeUndefined();
	});
});
