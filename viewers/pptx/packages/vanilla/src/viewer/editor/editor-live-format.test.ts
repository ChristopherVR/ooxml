import { formatEditPatch } from 'ooxml-ui/pptx';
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

function make() {
	const slide = { id: 's', rId: 'r', slideNumber: 1, elements: [ELEMENT] } as PptxSlide;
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
