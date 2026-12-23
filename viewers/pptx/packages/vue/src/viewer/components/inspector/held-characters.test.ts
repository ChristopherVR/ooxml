/** The character fields of the Format pane keep to the words that were selected in the text. */
import { mount } from '@vue/test-utils';
import { liveTextFormatPatch } from 'ooxml-ui/pptx';
import type { PptxElement, TextSegment } from 'pptx-viewer-core';
import { afterEach, expect, it } from 'vitest';

import TextPanel from './TextPanel.vue';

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

it('changes and shows those words', async () => {
	let element = box();
	const panel = mount(TextPanel, { props: { element }, attachTo: document.body });
	/** What the pane's wiring writes for the last change. */
	const write = async () => {
		const patch = panel.emitted<[Partial<PptxElement>]>('update')!.at(-1)![0];
		element = { ...element, ...liveTextFormatPatch(element, patch) } as PptxElement;
		await panel.setProps({ element });
	};
	goToPane();
	const size = panel.get<HTMLInputElement>('input[type="number"]');
	await size.setValue('30');
	await write();
	await panel.get('.pptx-vue-text-toggle').trigger('click');
	await write();
	expect(runs(element)).toEqual([
		['two ', 24, undefined],
		['words', 40, undefined],
	]);
	expect(size.element.value).toBe('30');
	expect(panel.get('.pptx-vue-text-toggle').attributes('aria-pressed')).toBe('true');
	goToSlide();
	await panel.vm.$nextTick();
	expect(size.element.value).toBe('18');
	panel.unmount();
});
