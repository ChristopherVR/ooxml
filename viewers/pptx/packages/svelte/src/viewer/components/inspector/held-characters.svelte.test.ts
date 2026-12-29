/** The character fields of the Format pane keep to the words that were selected in the text. */
import type { PptxElement, TextSegment } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, expect, it } from 'vitest';

import { EditorState } from '../../editor/editor-state.svelte';
import TextSection from './TextSection.svelte';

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
	const editor = new EditorState({ getCurrent: () => 0, getHandler: () => null });
	editor.editable = true;
	editor.setSlides([{ id: 's1', rId: 'r1', slideNumber: 1, elements: [box()] }]);
	editor.select('a');
	const current = () => editor.slides[0]!.elements[0]!;
	const props = $state({ editor, el: current() });
	const target = document.body.appendChild(document.createElement('div'));
	const section = mount(TextSection, { target, props });
	flushSync();
	goToPane();
	const color = target.querySelector<HTMLInputElement>('input[type="color"]')!;
	color.value = '#ff0000';
	color.dispatchEvent(new Event('input', { bubbles: true }));
	// The drag shows the shade on those words.
	expect(runs(current())[1]).toEqual(['words', 24, '#ff0000']);
	color.dispatchEvent(new Event('change', { bubbles: true }));
	expect(runs(current())).toEqual([
		['two ', 24, undefined],
		['words', 24, '#ff0000'],
	]);
	props.el = current();
	flushSync();
	expect(color.value).toBe('#ff0000');
	goToSlide();
	flushSync();
	expect(color.value).toBe('#111111');
	unmount(section);
	target.remove();
});
