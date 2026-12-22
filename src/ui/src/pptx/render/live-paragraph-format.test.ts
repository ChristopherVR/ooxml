// @vitest-environment jsdom
import type { PptxElement, PptxElementWithText, TextSegment, TextStyle } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it } from 'vitest';

import { attachInlineListController } from './inline-list-controller';
import type { InlineListController } from './inline-list-controller';
import { initializeInlineListDom } from './inline-list-dom';
import { createInlineListSeed } from './inline-list-seed';
import { buildInlineListStylePatch } from './inline-list-style';
import { paragraphsInTextRange } from './inline-paragraph-range';
import { seedPlainInlineText } from './inline-text-seed';
import { wholeTextStylePatch } from './inspector-helpers';
import { otherTargetsOf } from './inspector/mixed-target';
import {
	createLiveParagraphs,
	paragraphHomeFormat,
	paragraphStyleAtLiveSelection,
	steppedParagraphIndent,
} from './live-paragraph-state';
import { liveTextFormatPatch } from './live-text-format';
import { buildParagraphs } from './text-paragraphs';

type Box = PptxElement & PptxElementWithText;

const breakRun = (): TextSegment => ({ text: '\n', style: {}, isParagraphBreak: true });
const words = ['One', 'Two', 'Three'];

function box(extra: Partial<Box> = {}, run: Partial<TextSegment> = {}): Box {
	return {
		type: 'text',
		id: 'box',
		x: 0,
		y: 0,
		width: 200,
		height: 80,
		text: words.join('\n'),
		textStyle: { fontSize: 24 },
		textSegments: words.flatMap((text, index) => [
			...(index > 0 ? [breakRun()] : []),
			{ text, style: {}, ...run },
		]),
		...extra,
	} as Box;
}

function surfaceOf(): HTMLElement {
	const surface = document.createElement('div');
	surface.dataset.inlineEditor = '';
	document.body.append(surface);
	return surface;
}

const textNode = (surface: HTMLElement, text: string): Text => {
	const walker = document.createTreeWalker(surface, NodeFilter.SHOW_TEXT);
	let node = walker.nextNode() as Text | null;
	while (node && node.data !== text) {
		node = walker.nextNode() as Text | null;
	}
	return node!;
};

function select(surface: HTMLElement, from: string, to: string, collapsed = false): void {
	const range = document.createRange();
	range.setStart(textNode(surface, from), 1);
	range.setEnd(textNode(surface, to), collapsed ? 1 : 2);
	window.getSelection()!.removeAllRanges();
	window.getSelection()!.addRange(range);
}

function openPlain(element: Box): HTMLElement {
	const surface = surfaceOf();
	seedPlainInlineText(surface, element.textSegments, element.text ?? '', element.textStyle);
	return surface;
}

let controller: InlineListController | undefined;
function openList(element: Box): HTMLElement {
	const surface = surfaceOf();
	const seed = createInlineListSeed(element)!;
	initializeInlineListDom(surface, seed);
	controller = attachInlineListController(surface, seed);
	return surface;
}

const own = (patch: Partial<PptxElement> | undefined, key: keyof TextStyle) =>
	(patch as Box)
		.textSegments!.filter((segment) => segment.text !== '\n')
		.map((segment) => segment.paragraphProperties?.[key]);
const bullet = { bulletInfo: { char: '•' } };

afterEach(() => {
	controller?.dispose();
	controller = undefined;
	window.getSelection()?.removeAllRanges();
	document.body.replaceChildren();
});

describe('a paragraph format while text is edited', () => {
	const updates: [keyof TextStyle, number | string][] = [
		['align', 'center'],
		['paragraphMarginLeft', 24],
		['paragraphIndent', 12],
		['paragraphSpacingBefore', 8],
		['paragraphSpacingAfter', 8],
		['lineSpacing', 1.5],
		['lineSpacingExactPt', 20],
	];

	it.each(updates)('%s changes only the paragraph that holds the caret', (key, value) => {
		const element = box();
		select(openPlain(element), 'Two', 'Two', true);
		const patch = liveTextFormatPatch(element, wholeTextStylePatch(element, { [key]: value }));
		expect(own(patch, key)).toEqual([undefined, value, undefined]);
		expect((patch as Box).textStyle).toEqual({ fontSize: 24 });
	});

	it.each(updates)('%s changes only the selected paragraphs of a list', (key, value) => {
		const element = box({}, bullet);
		select(openList(element), 'Two', 'Three');
		const { snapshot } = controller!.read() as { snapshot: { textSegments: TextSegment[] } };
		const draft = { ...element, textSegments: snapshot.textSegments };
		const patch = buildInlineListStylePatch(draft, { [key]: value }, null);
		expect(own(patch, key)).toEqual([undefined, value, value]);
	});

	it('shows the new indent, also in a box whose body has one', () => {
		const element = box({ textStyle: { fontSize: 24, paragraphMarginLeft: 10 } });
		select(openPlain(element), 'Two', 'Two', true);
		const patch = liveTextFormatPatch(element, steppedPatch(element, 20));
		const margins = buildParagraphs({ ...element, ...patch } as Box).map((p) => p.marginLeftPx);
		expect(margins).toEqual([10, 30, 10]);
	});

	it('steps the indent from the paragraph being edited', () => {
		const indents = [{ marginLeft: 5 }, { marginLeft: 40, indent: -8 }, {}];
		const element = box({ paragraphIndents: indents });
		expect(steppedParagraphIndent(element, 24)).toMatchObject({ paragraphMarginLeft: 29 });
		select(openPlain(element), 'Two', 'Two', true);
		expect(paragraphStyleAtLiveSelection(element)).toMatchObject({ paragraphIndent: -8 });
		const patch = liveTextFormatPatch(element, steppedPatch(element, 24)) as Box;
		expect(patch.paragraphIndents).toEqual([{ marginLeft: 5 }, { marginLeft: 64, indent: -8 }, {}]);
	});

	it('shows an indented list paragraph in the open editor', () => {
		const element = box({ paragraphIndents: [{}, {}, {}] }, bullet);
		select(openList(element), 'Two', 'Two', true);
		const read = controller!.read() as { snapshot: { elementId: string; text: string } };
		const patch = liveTextFormatPatch(element, steppedPatch(element, 30), read.snapshot) as Box;
		const shown = controller!.format({ ...read.snapshot, textSegments: patch.textSegments! });
		expect(shown).toMatchObject({
			kind: 'supported',
			paragraphs: [{}, { marginLeftPx: 30 }, {}],
		});
		expect(shown).not.toMatchObject({ paragraphs: [{ marginLeftPx: 30 }, {}, {}] });
		expect(patch.paragraphIndents?.map((entry) => entry.marginLeft)).toEqual([
			undefined,
			30,
			undefined,
		]);
	});

	it('changes the box when every paragraph is selected, or none is being edited', () => {
		const element = box();
		const whole = wholeTextStylePatch(element, { lineSpacing: 2 });
		expect(liveTextFormatPatch(element, whole)).toBe(whole);
		select(openPlain(element), 'One', 'Three');
		const patch = liveTextFormatPatch(element, whole) as Box;
		expect(patch.textStyle).toMatchObject({ lineSpacing: 2 });
		expect(own(patch, 'lineSpacing')).toEqual([undefined, undefined, undefined]);
	});
});

const steppedPatch = (element: Box, delta: number) =>
	wholeTextStylePatch(element, steppedParagraphIndent(element, delta));

describe('paragraphsInTextRange', () => {
	const segments = [{ text: 'ab', style: {} }, breakRun(), { text: '', style: {} }, breakRun()];
	it.each([
		[0, 0, { first: 0, last: 1 }],
		[2, 2, { first: 0, last: 1 }],
		[3, 3, { first: 2, last: 3 }],
		[1, 3, { first: 0, last: 3 }],
		[4, 4, undefined],
	])('finds the paragraphs of %i to %i', (start, end, expected) => {
		expect(paragraphsInTextRange(segments, start, end)).toEqual(expected);
	});

	it('leaves out a paragraph the selection only reaches the start of', () => {
		const two = [{ text: 'ab', style: {} }, breakRun(), { text: 'cd', style: {} }];
		expect(paragraphsInTextRange(two, 0, 3)).toEqual({ first: 0, last: 1 });
		expect(paragraphsInTextRange(two, 0, 4)).toEqual({ first: 0, last: 2 });
	});
});

describe('paragraphs with formats of their own', () => {
	const indents = [{ marginLeft: 5 }, { marginLeft: 40, indent: -8 }, {}];
	/** A box whose paragraphs have the alignments and indents given. */
	const varied = () => {
		const element = box({ paragraphIndents: structuredClone(indents) });
		element.textSegments![2]!.paragraphProperties = { align: 'center', lineSpacing: 2 };
		return element;
	};

	it('steps each paragraph from its own indent and leaves no trace of the step', () => {
		const element = varied();
		const whole = steppedPatch(element, 24) as Box;
		expect(whole.paragraphIndents!.map((entry) => entry.marginLeft)).toEqual([29, 64, 24]);
		expect(buildParagraphs({ ...element, ...whole } as Box).map((p) => p.marginLeftPx)).toEqual([
			29, 64, 24,
		]);
		expect(Object.getOwnPropertySymbols(whole.textStyle ?? {})).toEqual([]);
		const back = steppedPatch({ ...element, ...whole } as Box, -48) as Box;
		expect(back.paragraphIndents!.map((entry) => entry.marginLeft)).toEqual([0, 16, 0]);
	});

	it('steps only the selected paragraphs of a list, each from its own', () => {
		const element = box({ paragraphIndents: structuredClone(indents) }, bullet);
		select(openList(element), 'Two', 'Three');
		const { snapshot } = controller!.read() as {
			snapshot: { elementId: string; text: string };
		};
		const patch = liveTextFormatPatch(element, steppedPatch(element, 10), snapshot) as Box;
		expect(patch.paragraphIndents!.map((entry) => entry.marginLeft)).toEqual([5, 50, 10]);
	});

	it('shows the paragraph at the caret, and nothing where the selected ones disagree', () => {
		const element = varied();
		const surface = openPlain(element);
		select(surface, 'Two', 'Two', true);
		expect(paragraphHomeFormat(paragraphStyleAtLiveSelection(element))).toMatchObject({
			align: 'center',
			lineSpacing: 2,
		});
		select(surface, 'One', 'Two');
		const style = paragraphStyleAtLiveSelection(element);
		expect(otherTargetsOf(style)).toHaveLength(1);
		expect(paragraphHomeFormat(style)).toMatchObject({ align: undefined, lineSpacing: 'mixed' });
	});

	it('tells a control when the caret enters another format, and only then', () => {
		const element = varied();
		const surface = openPlain(element);
		select(surface, 'Two', 'Two', true);
		const live = createLiveParagraphs();
		const seen: unknown[] = [];
		const style = live.style(element);
		expect(live.style(element)).toBe(style);
		const stop = live.subscribe(() => seen.push(live.style(element)?.align));
		const moved = () => document.dispatchEvent(new Event('selectionchange'));
		moved();
		expect(seen).toEqual([]);
		select(surface, 'One', 'One', true);
		moved();
		expect(seen).toHaveLength(1);
		expect(seen[0]).not.toBe('center');
		stop();
		select(surface, 'Two', 'Two', true);
		moved();
		expect(seen).toHaveLength(1);
	});

	it('stops by itself once the control has left the page', () => {
		const element = varied();
		const surface = openPlain(element);
		const host = document.createElement('div');
		const live = createLiveParagraphs();
		live.style(element);
		let calls = 0;
		live.subscribe(() => (calls += 1), host);
		select(surface, 'Two', 'Two', true);
		document.dispatchEvent(new Event('selectionchange'));
		document.body.append(host);
		document.dispatchEvent(new Event('selectionchange'));
		expect(calls).toBe(0);
	});

	it('opens the editor that draws them, unless the open one holds newer text', () => {
		expect(createInlineListSeed(box())).toBeUndefined();
		const element = varied();
		expect(createInlineListSeed(element)).toBeDefined();
		expect(createInlineListSeed(element, { shownText: 'One\nTwo\nThree' })).toBeDefined();
		expect(createInlineListSeed(element, { shownText: 'One\nTwo\nThree!' })).toBeUndefined();
		// A list always needs the list editor.
		expect(createInlineListSeed(box({}, bullet), { shownText: 'x' })).toBeDefined();
	});
});
