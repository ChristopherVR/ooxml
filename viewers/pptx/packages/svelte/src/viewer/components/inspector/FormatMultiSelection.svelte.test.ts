import { SHAPE_QUICK_STYLES } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import type { Component } from 'svelte';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it } from 'vitest';

import { EditorState } from '../../editor/editor-state.svelte';
import FillStrokeSection from './FillStrokeSection.svelte';
import QuickStylesGallery from './QuickStylesGallery.svelte';
import TextSection from './TextSection.svelte';

/**
 * The Format pane's own controls over two selected elements: the primary and
 * the other get what the shared planner makes of the same change.
 */

interface Facts {
	shapeStyle: Record<string, unknown>;
	textStyle: Record<string, unknown>;
	textSegments: { style: Record<string, unknown> }[];
}

let cleanup: (() => void) | undefined;

afterEach(() => {
	cleanup?.();
	cleanup = undefined;
});

const shape = (id: string, shapeStyle: Record<string, unknown>): PptxElement =>
	({
		id,
		type: 'shape',
		shapeType: 'rect',
		x: 0,
		y: 0,
		width: 10,
		height: 10,
		text: 'hi',
		textStyle: { color: '#000000' },
		textSegments: [{ text: 'hi', style: { color: '#123456' } }],
		shapeStyle,
	}) as unknown as PptxElement;

function setup(section: unknown, elements: PptxElement[]) {
	const editor = new EditorState({ getCurrent: () => 0, getHandler: () => null });
	editor.editable = true;
	editor.setSlides([{ id: 's1', rId: 'rId1', slideNumber: 1, elements }]);
	// The last one is the primary element, which the sections draw.
	editor.selection.setAll(elements.map((el) => el.id).reverse());
	const target = document.createElement('div');
	document.body.appendChild(target);
	const instance = mount(section as Component<{ editor: EditorState; el: PptxElement }>, {
		target,
		props: { editor, el: editor.selectedElement! },
	});
	flushSync();
	cleanup = () => {
		unmount(instance);
		target.remove();
	};
	const facts = (): Facts[] => elements.map(({ id }) => editor.elementById(id) as unknown as Facts);
	return { editor, target, facts };
}

describe('svelte Format pane controls over a multi-selection', () => {
	it('leaves the gradient of the other alone when the transparency changes', () => {
		const { target, facts } = setup(FillStrokeSection, [
			shape('a', { fillColor: '#111111', fillMode: 'solid' }),
			shape('b', { fillMode: 'gradient' }),
		]);
		const slider = target.querySelector<HTMLInputElement>('input[type="range"]')!;
		slider.value = '40';
		slider.dispatchEvent(new Event('input', { bubbles: true }));
		slider.dispatchEvent(new Event('change', { bubbles: true }));
		flushSync();
		expect(facts().map((el) => [el.shapeStyle.fillMode, el.shapeStyle.fillOpacity])).toEqual([
			['solid', 0.4],
			['gradient', 0.4],
		]);
	});

	it('gives both the line width of a Quick Style, as one undo step', () => {
		const { editor, target, facts } = setup(QuickStylesGallery, [
			shape('a', { strokeWidth: 4 }),
			shape('b', { strokeWidth: 6 }),
		]);
		target.querySelector<HTMLButtonElement>('[data-gallery-item]')!.click();
		flushSync();
		for (const el of facts()) {
			expect(el.shapeStyle).toMatchObject(SHAPE_QUICK_STYLES[0]!.style);
		}
		editor.undo();
		expect(facts().map((el) => el.shapeStyle.strokeWidth)).toEqual([4, 6]);
	});

	it.each([1, 2])('puts a text colour on the runs of each of %i selected elements', (count) => {
		const { target, facts } = setup(TextSection, [shape('a', {}), shape('b', {})].slice(0, count));
		const input = target.querySelector<HTMLInputElement>('input[type="color"]')!;
		input.value = '#ff00ff';
		input.dispatchEvent(new Event('input', { bubbles: true }));
		input.dispatchEvent(new Event('change', { bubbles: true }));
		flushSync();
		for (const el of facts()) {
			expect(el.textStyle.color).toBe('#ff00ff');
			expect(el.textSegments[0]!.style.color).toBe('#ff00ff');
		}
	});
});
