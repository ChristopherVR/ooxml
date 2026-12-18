import { formatEditPatch } from 'ooxml-ui/pptx';
import type { PptxElement, PptxHandler, PptxSlide, TextSegment } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';

import {
	setFontSizePatch,
	stepFontSizePatch,
	toggleTextFlagPatch,
} from './editor-format-mutations';
import { setAlignPatch } from './editor-paragraph-mutations';
import { EditorState } from './editor-state.svelte';
import { clearFormattingPatch } from './editor-text-extra-mutations';

/** The text in the model, from before the edit: what a patch built from it would write back. */
const ELEMENT = {
	type: 'text',
	id: 'box',
	x: 0,
	y: 0,
	width: 300,
	height: 40,
	text: 'Item',
	textStyle: { fontSize: 24 },
	textSegments: [
		{ text: 'Item', style: { align: 'left' }, paragraphProperties: { align: 'left' } },
	],
} as PptxElement;

function make(): EditorState {
	const editor = new EditorState({
		getCurrent: () => 0,
		getHandler: () => ({ save: vi.fn() }) as unknown as PptxHandler,
		onChange: vi.fn(),
	});
	editor.editable = true;
	const slide = { id: 's', rId: 'r', slideNumber: 1, elements: [structuredClone(ELEMENT)] };
	editor.setSlides([slide as PptxSlide]);
	editor.selection.set('box');
	return editor;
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

const boxOf = (editor: EditorState) =>
	editor.slides[0]!.elements[0] as PptxElement & { text: string; textSegments: TextSegment[] };

afterEach(() => {
	window.getSelection()?.removeAllRanges();
	document.body.innerHTML = '';
});

describe('formatting while the text is typed', () => {
	it.each([
		['Bold', toggleTextFlagPatch(ELEMENT, 'bold')],
		['Clear Formatting', clearFormattingPatch(ELEMENT)],
		['a font size', setFontSizePatch(ELEMENT, 40)],
		['a font size step', stepFontSizePatch(ELEMENT, 'increase')],
		['Centre', setAlignPatch(ELEMENT, 'center')],
		['a Format pane edit', formatEditPatch(ELEMENT, { textStyle: { color: '#ff0000' } })],
	])('%s never writes the text from before the edit', (_name, stale) => {
		const editor = make();
		openEditor('Item typed');
		editor.patchSelected(stale);
		expect(boxOf(editor).text).toBe('Item typed');
		expect(boxOf(editor).textSegments.map((run) => run.text)).toEqual(['Item typed']);
	});

	it('formats only the selected characters', () => {
		const editor = make();
		openEditor('Item typed', 5, 10);
		editor.patchSelected((current) => toggleTextFlagPatch(current, 'bold'));
		expect(boxOf(editor).textSegments.map((run) => [run.text, run.style?.bold])).toEqual([
			['Item ', undefined],
			['typed', true],
		]);
	});

	it('centres every run and the paragraph itself, whatever it declared', () => {
		const editor = make();
		editor.patchSelected((current) => setAlignPatch(current, 'center'));
		const [run] = boxOf(editor).textSegments;
		expect(run?.style?.align).toBe('center');
		expect(run?.paragraphProperties?.align).toBe('center');
	});
});
