// @vitest-environment jsdom
/** What an open list editor shows and saves of the paragraph format that is not on the runs. */
import type { PptxElement, PptxElementWithText, TextSegment } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it } from 'vitest';

import { applyInlineTextDraft } from './autosave-inline-draft';
import { attachInlineListController } from './inline-list-controller';
import type { InlineListController } from './inline-list-controller';
import { initializeInlineListDom } from './inline-list-dom';
import { elementWithDraft, formattedDraft } from './inline-list-draft';
import { createInlineListModelObserver } from './inline-list-model';
import { createInlineListSeed } from './inline-list-seed';
import { applyInlineListTabIndent } from './inline-list-tab';
import type { InlineTextEditSnapshot } from './inline-list-types';
import { buildInlineTextCommitPatch } from './inline-text-commit';
import { formatLiveText } from './live-text-format';
import { wholeTextStylePatch } from './inspector-helpers';
import { indentStepUpdate } from './paragraph-indent-step';
import { buildParagraphs } from './text-paragraphs';
import { applyTextStyleUpdate } from './text-style-update';

type Box = PptxElement & PptxElementWithText;

const breakRun = (): TextSegment => ({ text: '\n', style: {}, isParagraphBreak: true });

function box(runs: Partial<TextSegment>[], extra: Partial<Box> = {}): Box {
	const textSegments = runs.flatMap((run, index): TextSegment[] => [
		...(index > 0 ? [breakRun()] : []),
		{ text: `Text ${index + 1}`, style: {}, ...run },
	]);
	return {
		type: 'text',
		id: 'box',
		x: 0,
		y: 0,
		width: 200,
		height: 80,
		text: textSegments.map(({ text }) => text).join(''),
		textStyle: { lineSpacing: 1.5, paragraphSpacingAfter: 6 },
		textSegments,
		...extra,
	} as Box;
}

let controller: InlineListController | undefined;
function open(element: Box): HTMLElement {
	const surface = document.createElement('div');
	surface.dataset.inlineEditor = '';
	document.body.append(surface);
	const seed = createInlineListSeed(element)!;
	initializeInlineListDom(surface, seed);
	controller = attachInlineListController(surface, seed);
	return surface;
}

function read() {
	const result = controller!.read();
	if (result.kind !== 'supported') {
		throw new Error(result.reason);
	}
	return result;
}

/** Format the open editor as the bindings do; returns the element as the model then holds it. */
function format(element: Box, updates: Parameters<typeof wholeTextStylePatch>[1]): Box {
	const patch = formatLiveText(element, wholeTextStylePatch(element, updates), {
		read: () => read().snapshot,
		format: (snapshot) => controller!.format(snapshot).kind === 'supported',
	});
	return { ...element, ...patch } as Box;
}

/** Enter at the end of paragraph `index`: the browser copies the block and empties it. */
function pressEnter(surface: HTMLElement, index: number, typed: string): void {
	const block = surface.children[index]!;
	const next = block.cloneNode(true) as HTMLElement;
	next.querySelector('span')!.textContent = typed;
	block.after(next);
	surface.dispatchEvent(new Event('input', { bubbles: true }));
}

const selectAll = (surface: HTMLElement) => window.getSelection()!.selectAllChildren(surface);

afterEach(() => {
	controller?.dispose();
	controller = undefined;
	window.getSelection()?.removeAllRanges();
	document.body.replaceChildren();
});

describe('the first own property of a paragraph', () => {
	it('takes the rest of the body along when several paragraphs are indented', () => {
		const element = box([{ paragraphProperties: { paragraphMarginLeft: 48 } }, {}]);
		const patch = applyTextStyleUpdate(element, indentStepUpdate(48, 48), null).patch as Box;
		expect(patch.textSegments![2]!.paragraphProperties).toEqual({
			lineSpacing: 1.5,
			paragraphSpacingAfter: 6,
			paragraphMarginLeft: 48,
		});
	});

	it('leaves a paragraph from a file to its inheritance', () => {
		const textStyle = { lineSpacing: 1.5, resolvedParagraphGeometry: { lineSpacing: 1.5 } };
		const element = box([{ paragraphProperties: { paragraphMarginLeft: 48 } }, {}], { textStyle });
		const patch = applyTextStyleUpdate(element, indentStepUpdate(48, 48), null).patch as Box;
		expect(patch.textSegments![2]!.paragraphProperties).toEqual({ paragraphMarginLeft: 48 });
	});

	it('does so for a list paragraph that gets its first level, but not with the indent', () => {
		const { textSegments } = box([{ bulletInfo: { char: '•' } }]);
		const body = { lineSpacing: 1.5, paragraphMarginLeft: 20 };
		const caret = { start: 0, end: 0 };
		const demoted = applyInlineListTabIndent(textSegments!, caret, 'demote', body);
		expect(demoted).toMatchObject({
			textSegments: [{ paragraphLevel: 1, paragraphProperties: { lineSpacing: 1.5 } }],
		});
		expect(JSON.stringify(demoted)).not.toContain('paragraphMarginLeft');
	});
});

describe('a paragraph format of the whole box in an open editor', () => {
	const centred = { paragraphProperties: { align: 'center' as const, lineSpacing: 1.5 } };

	it('shows on a paragraph that has no properties of its own', () => {
		const element = box([centred, {}]);
		selectAll(open(element));
		const next = format(element, { lineSpacing: 2 });
		expect(next.textStyle).toMatchObject({ lineSpacing: 2 });
		const shown = read().paragraphs.map(({ lineHeight }) => lineHeight);
		expect(shown).toEqual(buildParagraphs(next).map(({ lineHeight }) => lineHeight));
		expect(shown[1]).toBe(shown[0]);
	});

	it('shows an indent held in the list of indents', () => {
		const element = box([{}, {}], {
			paragraphIndents: [{ marginLeft: 20 }, { marginLeft: 20 }],
		});
		selectAll(open(element));
		const next = format(element, { paragraphMarginLeft: 60 });
		expect(next.paragraphIndents).toEqual([{ marginLeft: 60 }, { marginLeft: 60 }]);
		expect(read().paragraphs.map(({ marginLeftPx }) => marginLeftPx)).toEqual([60, 60]);
	});

	it('is taken back with an Undo that only changes the body', () => {
		const element = box([centred, {}]);
		const observer = createInlineListModelObserver(element);
		selectAll(open(element));
		const patch = { textStyle: { ...element.textStyle, lineSpacing: 2 } };
		const draft = formattedDraft(read().snapshot, patch as Partial<PptxElement>);
		controller!.format(draft);
		observer.expect(draft);
		const formatted = { ...element, ...patch } as Box;
		expect(observer.check(formatted, controller!.read())).toEqual({ kind: 'current' });
		const undone = observer.check(element, controller!.read());
		expect(undone.kind).toBe('format');
		controller!.format((undone as { snapshot: InlineTextEditSnapshot }).snapshot);
		expect(read().paragraphs[1]!.lineHeight).toBe(buildParagraphs(element)[1]!.lineHeight);
	});
});

describe('an Undo of the format under text typed since', () => {
	it('keeps the typed text and drops the undone indents', () => {
		const levels = [{ marginLeft: 10 }, { marginLeft: 50 }];
		const element = box([{}, {}], { paragraphIndents: levels });
		const observer = createInlineListModelObserver(element);
		const surface = open(element);
		const indents = [{ marginLeft: 30 }, { marginLeft: 70 }];
		const patch = { paragraphIndents: indents } as Partial<PptxElement>;
		const draft = formattedDraft(read().snapshot, patch);
		controller!.format(draft);
		observer.expect(draft);
		expect(observer.check({ ...element, ...patch } as Box, read()).kind).toBe('current');
		pressEnter(surface, 0, 'New');

		const undone = observer.check(element, read());
		const { snapshot } = undone as { snapshot: InlineTextEditSnapshot };
		expect(undone.kind).toBe('format');
		expect(controller!.format(snapshot).kind).toBe('supported');
		// The bindings that hear of every format must not take this one for a change to come.
		observer.expect(snapshot);
		const after = read();
		expect(observer.check(element, after)).toEqual({ kind: 'current' });
		expect(after.snapshot.text).toBe('Text 1\nNew\nText 2');
		expect(after.paragraphs.map(({ marginLeftPx }) => marginLeftPx)).toEqual([10, 10, 50]);
		const commit = buildInlineTextCommitPatch(element, after.snapshot.text, after.snapshot);
		expect((commit as Box).paragraphIndents).toEqual([levels[0], levels[0], levels[1]]);
	});
});

describe('the list of indents after Enter', () => {
	const levels = [{ marginLeft: 10 }, { marginLeft: 50 }, { marginLeft: 10 }];
	const moved = [levels[0], levels[0], levels[1], levels[2]];
	const margins = [10, 10, 50, 10];

	it('stays with its paragraphs on screen and on commit', () => {
		const element = box([{}, {}, {}], { paragraphIndents: levels });
		const surface = open(element);
		expect(buildInlineTextCommitPatch(element, element.text!, read().snapshot)).toBeUndefined();
		pressEnter(surface, 0, 'New');
		const { snapshot, paragraphs } = read();
		expect(paragraphs.map(({ marginLeftPx }) => marginLeftPx)).toEqual(margins);
		const patch = buildInlineTextCommitPatch(element, snapshot.text, snapshot);
		expect((patch as Box).paragraphIndents).toEqual(moved);
	});

	it('gives a step the right start, and keeps the others', () => {
		const element = box([{}, {}, {}], { paragraphIndents: levels });
		const surface = open(element);
		pressEnter(surface, 0, 'New');
		const text = surface.children[2]!.querySelector('span')!.firstChild!;
		window.getSelection()!.setBaseAndExtent(text, 1, text, 1);
		const next = format(element, indentStepUpdate(50, 20));
		expect(next.paragraphIndents!.map(({ marginLeft }) => marginLeft)).toEqual([10, 10, 70, 10]);
		expect(read().paragraphs.map(({ marginLeftPx }) => marginLeftPx)).toEqual([10, 10, 70, 10]);
		// The model holds it now, so ending the edit has nothing left to write.
		const { snapshot } = read();
		expect(buildInlineTextCommitPatch(next, snapshot.text, snapshot)).toBeUndefined();
	});

	it('is matched by its text where only that is known', () => {
		const element = box([{}, {}, {}], { paragraphIndents: levels });
		const text = 'Text 1\nNew\nText 2\nText 3';
		expect((buildInlineTextCommitPatch(element, text) as Box).paragraphIndents).toEqual(moved);
		const slide = { id: 's', rId: 'r', slideNumber: 1, elements: [element] };
		const [saved] = applyInlineTextDraft([slide], { elementId: 'box', text });
		expect((saved!.elements[0] as Box).paragraphIndents).toEqual(moved);
		const draft = { elementId: 'box', text, textSegments: box([{}, {}, {}, {}]).textSegments! };
		expect(elementWithDraft(element, draft).paragraphIndents).toEqual(moved);
	});
});

describe('an empty run', () => {
	it('beside text adds no line and leaves the text open to formatting', () => {
		const element = box([{}, {}], { paragraphIndents: [{ marginLeft: 10 }, {}] });
		element.textSegments!.splice(1, 0, { text: '', style: { bold: true } });
		const surface = open(element);
		expect(surface.querySelectorAll('br')).toHaveLength(0);
		selectAll(surface);
		expect(controller!.readSelection().kind).toBe('supported');
		const next = format(element, { italic: true });
		expect(next.textSegments![0]!.style.italic).toBe(true);
	});

	it('holds the empty last line of a paragraph, and is no text of it', () => {
		const element = box([{}, {}], { paragraphIndents: [{ marginLeft: 10 }, {}] });
		const soft: TextSegment = { text: '\n', style: {}, isLineBreak: true };
		element.textSegments!.splice(1, 0, soft, { text: '', style: {} });
		const surface = open(element);
		expect(surface.firstElementChild!.querySelectorAll('br')).toHaveLength(2);
		expect(read().snapshot.text).toBe('Text 1\n\nText 2');
		const held = surface.querySelector('[data-pptx-empty-run]')!;
		window.getSelection()!.setBaseAndExtent(held, 0, held, 0);
		expect(controller!.readSelection()).toMatchObject({ bodyRange: { start: 7, end: 7 } });
		format(element, { align: 'center' });
		expect(window.getSelection()!.anchorNode).toBe(held);
		selectAll(surface);
		expect(format(element, { italic: true }).textSegments![0]!.style.italic).toBe(true);
	});

	it('holds the line of a paragraph without text, once', () => {
		const element = box([{}, { text: '' }], { paragraphIndents: [{ marginLeft: 10 }, {}] });
		element.textSegments!.push({ text: '', style: {} });
		expect(open(element).lastElementChild!.querySelectorAll('br')).toHaveLength(1);
	});
});
