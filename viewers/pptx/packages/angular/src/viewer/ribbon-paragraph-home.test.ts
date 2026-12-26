/**
 * The Paragraph adapter reflects alignment into the shared strip and routes its
 * indent/alignment intents to the existing native edits. No Angular TestBed
 * (see `vitest.config.ts`): the component is built with stubbed signals.
 */
import { Injector, runInInjectionContext, signal } from '@angular/core';
import { seedPlainInlineText } from 'ooxml-ui/pptx';
import type { PptxElement, TextSegment } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { EditorStateService } from './editor-state.service';
import { RibbonParagraphControlsComponent } from './ribbon-paragraph-controls.component';

function create(textStyle: Record<string, unknown>, canEdit: boolean) {
	const component = runInInjectionContext(
		Injector.create({
			providers: [{ provide: EditorStateService, useValue: { selectedIds: () => [] } }],
		}),
		() => new RibbonParagraphControlsComponent(),
	);
	Object.assign(component, {
		canEdit: signal(canEdit),
		selectedElement: signal({
			type: 'text',
			id: 'p',
			x: 0,
			y: 0,
			width: 1,
			height: 1,
			text: 'Hello',
			textStyle,
		}),
	});
	return component;
}
const intent = (id: string) => new CustomEvent('home-request', { detail: { id } });

describe('ribbonParagraphControlsComponent shared strip', () => {
	it('reflects alignment and gates on edit rights', () => {
		const view = create({ align: 'justify' }, true)['paragraphView']();
		expect(view.controls['home.paragraph.justify']?.pressed).toBeTruthy();
		expect(view.controls['home.paragraph.alignLeft']?.pressed).toBeFalsy();
		expect(view.controls['home.paragraph.alignLeft']?.disabled).toBeFalsy();
		const readOnly = create({}, false)['paragraphView']();
		expect(readOnly.controls['home.paragraph.alignLeft']?.disabled).toBeTruthy();
	});

	it('routes intents to the native indent and alignment edits', () => {
		const component = create({}, true);
		const indent = vi
			.spyOn(component as never, 'changeIndent' as never)
			.mockReturnValue(undefined as never);
		const align = vi
			.spyOn(component as never, 'setAlign' as never)
			.mockReturnValue(undefined as never);
		component['paragraphRequest'](intent('home.paragraph.increaseIndent'));
		component['paragraphRequest'](intent('home.paragraph.decreaseIndent'));
		component['paragraphRequest'](intent('home.paragraph.alignCenter'));
		expect(indent.mock.calls).toStrictEqual([[24], [-24]]);
		expect(align).toHaveBeenCalledExactlyOnceWith('center');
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
	const component = create({}, true);
	Object.assign(component, { selectedElement: signal(element) });
	const patch = vi.spyOn(component as never, 'patch' as never).mockReturnValue(undefined as never);
	component['paragraphRequest'](intent('home.paragraph.increaseIndent'));
	expect(patch).toHaveBeenCalledExactlyOnceWith(
		expect.objectContaining({ paragraphMarginLeft: 64 }),
	);
	close();
});

it('shows the alignment of the paragraph that holds the caret, as the caret moves', () => {
	const { element, close } = openSecondParagraph();
	element.textSegments[2]!.paragraphProperties = { align: 'right' };
	const component = create({}, true);
	Object.assign(component, { selectedElement: signal(element) });
	const pressed = () => component['paragraphView']().controls['home.paragraph.alignRight']?.pressed;
	expect(pressed()).toBeTruthy();
	const surface = document.querySelector('[data-inline-editor]')!;
	window.getSelection()!.setBaseAndExtent(surface, 0, surface, 0);
	document.dispatchEvent(new Event('selectionchange'));
	expect(pressed()).toBeFalsy();
	close();
});
