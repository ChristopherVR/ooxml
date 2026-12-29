/** The character fields of the Format pane keep to the words that were selected in the text. */
import type { PptxElement, TextSegment } from 'pptx-viewer-core';
import { afterEach, expect, it, vi } from 'vitest';

import { createApplyToSelected } from '../../editor/editor-apply-to-selected';
import { createLiveColorActions } from '../../editor/editor-live-colors';
import { createEditorOps } from '../../editor/editor-operations';
import { createInitialViewerState, createStore } from '../../state';
import { createTextSection } from './text-section';
import type { InspectorHandlers, InspectorState } from './types';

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

afterEach(goToSlide);

it('changes and shows those words', () => {
	const store = createStore({
		...createInitialViewerState(),
		slides: [{ id: 's1', rId: 'r1', slideNumber: 1, elements: [box()] }],
		editable: true,
		selectedElementId: 'a',
		selectedElementIds: ['a'],
	});
	const ops = createEditorOps({ store, getHandler: () => null, onHistoryChange: vi.fn() });
	const applyToSelected = createApplyToSelected(store, ops);
	const { liveColor } = createLiveColorActions({ store, ops, applyToSelected });
	const section = createTextSection(
		document,
		(key) => key,
		() => document.createElement('section'),
		{ liveColor, pushRecentColor: () => {} } as unknown as InspectorHandlers,
	);
	document.body.append(section.el);
	const current = () => store.get().slides[0]!.elements[0]!;
	const show = () =>
		section.update({
			hasSelection: true,
			canText: true,
			selectedElement: current(),
			textStyle: (current() as { textStyle?: object }).textStyle,
		} as unknown as InspectorState);
	show();
	goToPane();
	const color = section.el.querySelector<HTMLInputElement>('input[type="color"]')!;
	color.value = '#ff0000';
	color.dispatchEvent(new Event('input'));
	// The drag shows the shade on those words.
	expect(runs(current())[1]).toEqual(['words', 24, '#ff0000']);
	color.dispatchEvent(new Event('change'));
	expect(runs(current())).toEqual([
		['two ', 24, undefined],
		['words', 24, '#ff0000'],
	]);
	show();
	expect(color.value).toBe('#ff0000');
	goToSlide();
	expect(color.value).toBe('#111111');
	section.el.remove();
});
