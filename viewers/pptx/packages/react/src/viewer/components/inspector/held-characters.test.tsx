// @vitest-environment happy-dom
/** The character fields of the Format pane keep to the words that were selected in the text. */
import type { PptxElement, TextSegment } from 'pptx-viewer-core';
import { act } from 'react';
import { afterEach, expect, it } from 'vitest';

import {
	api,
	colorInput,
	fire,
	renderHarness,
	setUpColourDragHarness,
} from './colour-drag.test-support';

/** Select "words" in the text of the box, then press in the Format pane, which ends the edit. */
function goToPane(): void {
	const surface = document.createElement('div');
	surface.dataset.inlineEditor = '';
	surface.textContent = 'two words';
	const pane = document.createElement('div');
	pane.dataset.pptxInspector = '';
	document.body.append(surface, pane);
	window.getSelection()!.setBaseAndExtent(surface.firstChild!, 4, surface.firstChild!, 9);
	pane.dispatchEvent(new Event('pointerdown', { bubbles: true, composed: true }));
	window.getSelection()!.removeAllRanges();
	surface.remove();
	pane.remove();
}

/** Go back to the slide, which lets go of the words. */
function goToSlide(): void {
	const viewport = document.createElement('div');
	viewport.dataset.pptxViewport = '';
	document.body.append(viewport);
	viewport.dispatchEvent(new Event('pointerdown', { bubbles: true, composed: true }));
	viewport.remove();
}

const box = (): PptxElement =>
	({
		id: 'a',
		type: 'text',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		text: 'two words',
		textStyle: { color: '#111111', fontSize: 24 },
		textSegments: [{ text: 'two words', style: { fontSize: 24 } }],
	}) as unknown as PptxElement;
/** The size and colour of each run. */
const runs = (element: PptxElement) =>
	(element as { textSegments?: TextSegment[] }).textSegments!.map(({ text, style }) => [
		text,
		style.fontSize,
		style.color,
	]);

setUpColourDragHarness();
afterEach(() => act(goToSlide));

it('changes and shows those words, one undo step a change', () => {
	renderHarness([box()]);
	act(() => api!.select('a'));
	act(goToPane);
	act(() => api!.format({ fontSize: 40 }));
	fire(colorInput('text'), 'input', '#ff0000');
	// The drag shows the shade on those words.
	expect(runs(api!.element('a'))[1]).toEqual(['words', 40, '#ff0000']);
	fire(colorInput('text'), 'change', '#ff0000');
	expect(runs(api!.element('a'))).toEqual([
		['two ', 24, undefined],
		['words', 40, '#ff0000'],
	]);
	expect(colorInput('text').value).toBe('#ff0000');
	const size = document.querySelector<HTMLInputElement>('[data-pptx-text-card] input')!;
	expect(size.value).toBe('30');
	act(goToSlide);
	expect(size.value).toBe('18');
	act(() => api!.undo());
	act(() => api!.undo());
	expect(runs(api!.element('a'))).toEqual([['two words', 24, undefined]]);
});
