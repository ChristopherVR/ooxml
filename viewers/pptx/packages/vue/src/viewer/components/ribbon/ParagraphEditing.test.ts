/**
 * Home > Paragraph and Editing: the Vue adapters reflect state into the shared
 * strips and keep the native text-style edit and the find-panel toggle.
 */
import { mount } from '@vue/test-utils';
import { registerPptxWebControls, seedPlainInlineText } from 'ooxml-ui/pptx';
import type { PptxElement, TextSegment } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import EditingSection from './EditingSection.vue';
import ParagraphGroup from './ParagraphGroup.vue';

registerPptxWebControls();

const textElement = (textStyle: Record<string, unknown>) =>
	({
		type: 'text',
		id: 'para',
		x: 0,
		y: 0,
		width: 100,
		height: 20,
		text: 'Hello',
		textStyle,
	}) as never;

describe('vue paragraph group', () => {
	it('reflects alignment, applies edits and stays inert when read-only', async () => {
		const onUpdateTextStyle = vi.fn();
		const wrapper = mount(ParagraphGroup, {
			props: {
				canEdit: true,
				selectedElement: textElement({ align: 'center', paragraphMarginLeft: 30 }),
				onUpdateTextStyle,
			},
		});
		const button = (id: string) =>
			wrapper.element.querySelector<HTMLButtonElement>(
				`[data-ribbon-control="home.paragraph.${id}"]`,
			)!;
		expect(button('alignCenter').getAttribute('aria-pressed')).toBe('true');
		button('alignRight').click();
		button('decreaseIndent').click();
		expect(onUpdateTextStyle.mock.calls).toStrictEqual([
			[{ align: 'right' }],
			[expect.objectContaining({ paragraphMarginLeft: 6 })],
		]);
		await wrapper.setProps({ canEdit: false });
		expect(button('alignLeft').disabled).toBeTruthy();
		button('alignLeft').click();
		expect(onUpdateTextStyle).toHaveBeenCalledTimes(2);
		wrapper.unmount();
	});
});

describe('vue paragraph galleries', () => {
	it('hosts the Bullets and Numbering libraries in the shared element and toggles lists', async () => {
		const onUpdateTextStyle = vi.fn();
		const wrapper = mount(ParagraphGroup, {
			props: { canEdit: true, selectedElement: textElement({}), onUpdateTextStyle },
			attachTo: document.body,
		});
		for (const id of ['bullets', 'numbering']) {
			const slot = wrapper.element.querySelector(`[data-ribbon-control="home.paragraph.${id}"]`)!;
			expect(slot.querySelector('pptx-ui-ribbon-gallery[chevron-only]')).toBeTruthy();
		}
		wrapper.element
			.querySelector<HTMLButtonElement>('[data-ribbon-control="home.paragraph.bullets"] > button')!
			.click();
		expect(onUpdateTextStyle).toHaveBeenCalledWith({ listType: 'bullet' });
		wrapper.unmount();
	});
});

describe('vue editing section', () => {
	it('runs Select All from the shared Select menu', () => {
		const onSelectAll = vi.fn();
		const wrapper = mount(EditingSection, {
			props: { onToggleFindReplace: vi.fn(), onSelectAll },
			attachTo: document.body,
		});
		const slot = wrapper.element.querySelector('[data-ribbon-control="home.editing.select"]')!;
		slot.querySelector('button')!.click();
		slot.querySelector<HTMLElement>('[data-value="selectAll"]')!.click();
		expect(onSelectAll).toHaveBeenCalledOnce();
		wrapper.unmount();
	});

	it('opens the find panel from both Find and Replace', () => {
		const onToggleFindReplace = vi.fn();
		const wrapper = mount(EditingSection, { props: { onToggleFindReplace } });
		for (const id of ['find', 'replace']) {
			wrapper.element
				.querySelector<HTMLButtonElement>(`[data-ribbon-control="home.editing.${id}"]`)!
				.click();
		}
		expect(onToggleFindReplace).toHaveBeenCalledTimes(2);
		wrapper.unmount();
	});
});

/** A box with an indent of its own on the second paragraph, open for typing with the caret there. */
function openSecondParagraph() {
	const element = {
		type: 'text',
		id: 'indents',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		text: 'One\nTwo',
		textStyle: {},
		textSegments: [
			{ text: 'One', style: {} },
			{ text: '\n', style: {}, isParagraphBreak: true },
			{ text: 'Two', style: {} },
		],
		paragraphIndents: [{}, { marginLeft: 40 }],
	} as unknown as PptxElement & { textSegments: TextSegment[] };
	const surface = document.createElement('div');
	surface.dataset.inlineEditor = '';
	document.body.append(surface);
	seedPlainInlineText(surface, element.textSegments, 'One\nTwo', {});
	const range = document.createRange();
	const walker = document.createTreeWalker(surface, NodeFilter.SHOW_TEXT);
	while (walker.nextNode() && walker.currentNode.textContent !== 'Two') {
		// The text node of the second paragraph.
	}
	range.setStart(walker.currentNode, 1);
	window.getSelection()!.removeAllRanges();
	window.getSelection()!.addRange(range);
	return { element, close: () => surface.remove() };
}

it('an indent step starts from the paragraph that holds the caret', () => {
	const { element, close } = openSecondParagraph();
	const onUpdateTextStyle = vi.fn();
	const wrapper = mount(ParagraphGroup, {
		props: { canEdit: true, selectedElement: element, onUpdateTextStyle },
	});
	wrapper.element
		.querySelector<HTMLButtonElement>('[data-ribbon-control="home.paragraph.increaseIndent"]')!
		.click();
	expect(onUpdateTextStyle).toHaveBeenCalledExactlyOnceWith(
		expect.objectContaining({ paragraphMarginLeft: 64 }),
	);
	wrapper.unmount();
	close();
});

it('shows the alignment of the paragraph that holds the caret, as the caret moves', async () => {
	const { element, close } = openSecondParagraph();
	element.textSegments[2]!.paragraphProperties = { align: 'right' };
	const wrapper = mount(ParagraphGroup, {
		props: { canEdit: true, selectedElement: element, onUpdateTextStyle: vi.fn() },
	});
	const pressed = () =>
		wrapper.element
			.querySelector('[data-ribbon-control="home.paragraph.alignRight"]')!
			.getAttribute('aria-pressed');
	expect(pressed()).toBe('true');
	const surface = document.querySelector('[data-inline-editor]')!;
	window.getSelection()!.setBaseAndExtent(surface, 0, surface, 0);
	document.dispatchEvent(new Event('selectionchange'));
	await wrapper.vm.$nextTick();
	expect(pressed()).not.toBe('true');
	wrapper.unmount();
	close();
});
