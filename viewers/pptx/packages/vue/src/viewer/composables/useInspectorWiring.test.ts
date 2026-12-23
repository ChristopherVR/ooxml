// @vitest-fresh-modules: the held paragraphs follow the page through listeners installed once per
// module instance, and a shared worker removes document listeners between files.
import { mount } from '@vue/test-utils';
import {
	createLiveParagraphs,
	formatEditPatch,
	heldParagraphs,
	SHAPE_QUICK_STYLES,
} from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide, TextSegment } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';
import { computed, ref, shallowRef } from 'vue';
import type { Component } from 'vue';

import EffectsPanel from '../components/inspector/EffectsPanel.vue';
import FillPanel from '../components/inspector/FillPanel.vue';
import TextPanel from '../components/inspector/TextPanel.vue';
import { useInspectorWiring } from './useInspectorWiring';

const shape = (id: string, fill: string, extra: Record<string, unknown> = {}): PptxElement =>
	({
		id,
		type: 'shape',
		shapeType: 'rect',
		x: 0,
		y: 0,
		width: 10,
		height: 10,
		shapeStyle: { fillColor: fill, strokeColor: '#000000' },
		...extra,
	}) as unknown as PptxElement;

function setup(
	selected: PptxElement[],
	inlineEdit?: Parameters<typeof useInspectorWiring>[0]['inlineEdit'],
) {
	const updateElement = vi.fn();
	const previewElement = vi.fn();
	const slides = shallowRef<PptxSlide[]>([]);
	const wiring = useInspectorWiring({
		slides,
		activeSlide: computed(() => undefined),
		activeSlideIndex: ref(0),
		selectedElements: computed(() => selected),
		pushHistory: vi.fn(),
		updateElement,
		previewElement,
		findActiveElement: () => undefined,
		inlineEdit,
	});
	return { wiring, updateElement, previewElement };
}

describe('a Format pane edit while the text is typed', () => {
	const box = shape('a', '#111111', {
		text: 'Item',
		textStyle: {},
		textSegments: [{ text: 'Item', style: {} }],
	});
	const draft = {
		elementId: 'a',
		text: 'Item typed',
		textSegments: [{ text: 'Item typed', style: {} }],
	};

	it.each([true, false])('keeps the typed text of a list draft (accepted: %s)', (accepted) => {
		const format = vi.fn(() => accepted);
		const { wiring, updateElement } = setup([box], {
			elementId: () => 'a',
			read: () => draft,
			format,
		});
		wiring.onInspectorUpdate(formatEditPatch(box, { textStyle: { color: '#ff0000' } }));
		expect(format).toHaveBeenCalledOnce();
		if (!accepted) {
			expect(updateElement).not.toHaveBeenCalled();
			return;
		}
		expect(updateElement).toHaveBeenCalledWith(
			'a',
			expect.objectContaining({
				text: 'Item typed',
				textSegments: [expect.objectContaining({ text: 'Item typed' })],
			}),
		);
	});
});

describe('useInspectorWiring multi-selection', () => {
	it('keeps the single-selection target hidden but formats the primary of a multi-selection', () => {
		const { wiring } = setup([shape('a', '#111111'), shape('b', '#222222')]);
		expect(wiring.inspectorElement.value).toBeUndefined();
		expect(wiring.inspectorElementForPanels.value?.id).toBe('a');
		expect(wiring.inspectorSelection.value.map((el) => el.id)).toEqual(['a', 'b']);
	});

	it('writes the primary as the undo step and the others without a snapshot', () => {
		const locked = shape('c', '#333333', { locks: { noMove: true } });
		const { wiring, updateElement, previewElement } = setup([
			shape('a', '#111111'),
			shape('b', '#222222'),
			locked,
		]);
		wiring.onInspectorUpdate({
			shapeStyle: { fillColor: '#ff0000', strokeColor: '#000000' },
		} as Partial<PptxElement>);
		expect(updateElement).toHaveBeenCalledTimes(1);
		expect(updateElement.mock.calls[0]![0]).toBe('a');
		expect(previewElement).toHaveBeenCalledTimes(1);
		expect(previewElement).toHaveBeenCalledWith('b', {
			shapeStyle: { fillColor: '#ff0000', strokeColor: '#000000' },
		});
	});
});

describe('useInspectorWiring per-element evaluation', () => {
	it('turns a gradient fill solid and reaches the text runs of the others', () => {
		const text = (id: string, style: Record<string, unknown>): PptxElement =>
			shape(id, '#111111', {
				shapeStyle: style,
				text: 'hi',
				textStyle: { fontSize: 18 },
				textSegments: [{ text: 'hi', style: { fontSize: 18 } }],
			});
		const { wiring, previewElement } = setup([
			text('a', { fillColor: '#111111', fillMode: 'solid' }),
			text('b', { fillColor: '#222222', fillMode: 'gradient', fillColorRef: { name: 'accent1' } }),
		]);
		wiring.onInspectorUpdate({
			shapeStyle: { fillColor: '#ff0000', fillMode: 'solid', fillColorRef: undefined },
			textStyle: { fontSize: 40 },
		} as unknown as Partial<PptxElement>);
		const patch = previewElement.mock.calls[0]![1] as {
			shapeStyle: Record<string, unknown>;
			textSegments: { style: { fontSize: number } }[];
		};
		expect(patch.shapeStyle).toMatchObject({ fillColor: '#ff0000', fillMode: 'solid' });
		expect(patch.shapeStyle.fillColorRef).toBeUndefined();
		expect(patch.textSegments[0]!.style.fontSize).toBe(40);
	});
});

interface Edited {
	shapeStyle: Record<string, unknown>;
	textStyle: Record<string, unknown>;
	textSegments: { style: Record<string, unknown> }[];
}

describe('useInspectorWiring with the panels that edit', () => {
	/** Mount `panel` over `a`, act on it, and return the patches `a` and `b` got. */
	async function edits(
		panel: Component,
		a: PptxElement,
		b: PptxElement,
		act: (wrapper: ReturnType<typeof mount>) => unknown,
	) {
		const { wiring, updateElement, previewElement } = setup([a, b]);
		const wrapper = mount(panel, { props: { element: a, onUpdate: wiring.onInspectorUpdate } });
		await act(wrapper);
		return [updateElement, previewElement].map((spy) => spy.mock.calls.at(-1)![1] as Edited);
	}

	it('leaves the gradient of the other alone when the transparency changes', async () => {
		const a = shape('a', '#111111', { shapeStyle: { fillColor: '#111111', fillMode: 'solid' } });
		const b = shape('b', '#222222', { shapeStyle: { fillMode: 'gradient' } });
		const [first, second] = await edits(FillPanel, a, b, (wrapper) =>
			wrapper.find('input[type="range"]').setValue('40'),
		);
		expect(first!.shapeStyle).toMatchObject({ fillMode: 'solid', fillOpacity: 0.4 });
		expect(second!.shapeStyle).toEqual({ fillMode: 'gradient', fillOpacity: 0.4 });
	});

	it('gives both the line width of a Quick Style', async () => {
		const a = shape('a', '#111111', { shapeStyle: { strokeWidth: 4 } });
		const b = shape('b', '#222222', { shapeStyle: { strokeWidth: 6 } });
		const patches = await edits(EffectsPanel, a, b, (wrapper) =>
			wrapper.find<HTMLButtonElement>('[data-gallery-item]').element.click(),
		);
		for (const patch of patches) {
			expect(patch.shapeStyle).toMatchObject(SHAPE_QUICK_STYLES[0]!.style);
		}
	});

	it('puts a text colour on the runs of both', async () => {
		const text = (id: string) =>
			shape(id, '#111111', {
				text: 'hi',
				textStyle: { color: '#000000' },
				textSegments: [{ text: 'hi', style: { color: '#123456' } }],
			});
		const patches = await edits(TextPanel, text('a'), text('b'), async (wrapper) => {
			const input = wrapper.find<HTMLInputElement>('input[type="color"]');
			input.element.value = '#ff00ff';
			await input.trigger('input');
			await input.trigger('change');
		});
		for (const patch of patches) {
			expect(patch.textStyle.color).toBe('#ff00ff');
			expect(patch.textSegments[0]!.style.color).toBe('#ff00ff');
		}
	});
});

const withSecond = (text: string) =>
	shape('a', '#111111', {
		text: `One\n${text}`,
		textStyle: {},
		textSegments: [
			{ text: 'One', style: {} },
			{ text: '\n', style: {}, isParagraphBreak: true },
			{ text, style: {} },
		],
	});

it.each([
	['formats the paragraph that was being edited before a click into the pane', 'Two'],
	['writes nothing when that paragraph is gone', 'Rewritten here'],
])('%s', (_, second) => {
	createLiveParagraphs();
	const box = withSecond(second);
	const surface = document.createElement('div');
	surface.setAttribute('data-inline-editor', '');
	surface.innerHTML = '<div>One</div><div>Two</div>';
	const pane = document.createElement('div');
	pane.setAttribute('data-pptx-inspector', '');
	document.body.append(surface, pane);
	window.getSelection()!.collapse(surface.lastElementChild!.firstChild, 1);
	pane.dispatchEvent(new Event('pointerdown', { bubbles: true }));
	surface.remove();
	expect(heldParagraphs(withSecond('Two'))).toBeDefined();
	const { wiring, updateElement } = setup([box]);
	try {
		wiring.onInspectorUpdate(formatEditPatch(box, { textStyle: { align: 'center' } }));
	} finally {
		const slide = document.createElement('div');
		slide.setAttribute('data-pptx-viewport', '');
		document.body.append(slide);
		slide.dispatchEvent(new Event('pointerdown', { bubbles: true }));
		slide.remove();
		pane.remove();
	}
	if (second !== 'Two') {
		expect(updateElement).not.toHaveBeenCalled();
		return;
	}
	const [, patch] = updateElement.mock.calls[0] as [string, { textSegments: TextSegment[] }];
	expect(patch.textSegments.map((run) => run.paragraphProperties?.align)).toEqual([
		undefined,
		undefined,
		'center',
	]);
});
