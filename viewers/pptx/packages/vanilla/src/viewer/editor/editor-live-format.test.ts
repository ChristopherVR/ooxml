// @vitest-fresh-modules: the held paragraphs follow the page through listeners installed once per
// module instance, and a shared worker removes document listeners between files.
import { createLiveParagraphs, formatEditPatch, heldParagraphs } from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide, TextSegment } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { createInitialViewerState, createStore } from '../state';
import { createApplyToSelected } from './editor-apply-to-selected';
import { createEditorOps } from './editor-operations';
import { createTextActions } from './editor-text-actions';

const ELEMENT = {
	type: 'text',
	id: 'box',
	x: 0,
	y: 0,
	width: 300,
	height: 40,
	text: 'Item',
	textStyle: { fontSize: 24 },
	textSegments: [{ text: 'Item', style: {} }],
} as PptxElement;

function make(element: PptxElement = ELEMENT) {
	const slide = { id: 's', rId: 'r', slideNumber: 1, elements: [element] } as PptxSlide;
	const store = createStore({
		...createInitialViewerState(),
		slides: [slide],
		currentSlide: 0,
		editable: true,
		selectedElementId: 'box',
		selectedElementIds: ['box'],
	});
	const apply = createApplyToSelected(
		store,
		createEditorOps({ store, getHandler: () => null, onHistoryChange: vi.fn() }),
	);
	const box = () =>
		store.get().slides[0]!.elements[0] as PptxElement & {
			text: string;
			textSegments: TextSegment[];
		};
	return { apply, box, actions: createTextActions(store, apply) };
}

/** An open plain inline editor holding `text`, with its characters `start`..`end` selected. */
function openEditor(text: string, start?: number, end?: number): HTMLElement {
	const surface = document.createElement('div');
	surface.setAttribute('data-inline-editor', '');
	surface.setAttribute('contenteditable', 'true');
	surface.textContent = text;
	document.body.append(surface);
	const selection = window.getSelection()!;
	selection.removeAllRanges();
	if (start !== undefined && end !== undefined) {
		const node = surface.firstChild!;
		selection.setBaseAndExtent(node, start, node, end);
	}
	return surface;
}

/** Leave the text for the Format pane with the caret in its second paragraph; ends it all again. */
function leaveSecondParagraph(): () => void {
	createLiveParagraphs();
	const surface = document.createElement('div');
	surface.setAttribute('data-inline-editor', '');
	surface.innerHTML = '<div>One</div><div>Two</div>';
	const pane = document.createElement('div');
	pane.setAttribute('data-pptx-inspector', '');
	document.body.append(surface, pane);
	window.getSelection()!.collapse(surface.lastElementChild!.firstChild, 1);
	pane.dispatchEvent(new Event('pointerdown', { bubbles: true }));
	surface.remove();
	return () => {
		const slide = document.createElement('div');
		slide.setAttribute('data-pptx-viewport', '');
		document.body.append(slide);
		slide.dispatchEvent(new Event('pointerdown', { bubbles: true }));
		slide.remove();
		pane.remove();
	};
}

const withSecond = (text: string) =>
	({
		...ELEMENT,
		text: `One\n${text}`,
		textStyle: {},
		textSegments: [
			{ text: 'One', style: {} },
			{ text: '\n', style: {}, isParagraphBreak: true },
			{ text, style: {} },
		],
	}) as PptxElement;

afterEach(() => {
	window.getSelection()?.removeAllRanges();
	document.body.innerHTML = '';
});

describe('formatting while the text is typed', () => {
	it.each([
		['Bold', (made: ReturnType<typeof make>) => made.actions.toggleBold()],
		['Clear Formatting', (made: ReturnType<typeof make>) => made.actions.clearFormatting()],
		['a font size step', (made: ReturnType<typeof make>) => made.actions.stepFontSize('increase')],
		['Centre', (made: ReturnType<typeof make>) => made.actions.setTextAlign('center')],
		[
			'a Format pane patch built from the model',
			(made: ReturnType<typeof make>) => {
				const stale = formatEditPatch(ELEMENT, { textStyle: { color: '#ff0000' } });
				made.apply(() => stale);
			},
		],
	])('%s never writes the text from before the edit', (_name, run) => {
		const made = make();
		openEditor('Item typed');
		run(made);
		expect(made.box().text).toBe('Item typed');
		expect(made.box().textSegments.map((segment) => segment.text)).toEqual(['Item typed']);
	});

	it('formats only the selected characters, from the Home tab too', () => {
		const made = make();
		openEditor('Item typed', 5, 10);
		made.actions.toggleBold();
		expect(made.box().textSegments.map((run) => [run.text, run.style?.bold])).toEqual([
			['Item ', undefined],
			['typed', true],
		]);
	});
});

it('writes nothing when the paragraph a Format pane value was typed for is gone', () => {
	const done = leaveSecondParagraph();
	try {
		expect(heldParagraphs(withSecond('Two'))).toBeDefined();
		const made = make(withSecond('Rewritten here'));
		const before = made.box();
		made.apply((element) => formatEditPatch(element, { textStyle: { align: 'center' } }));
		expect(made.box()).toBe(before);
	} finally {
		done();
	}
});
