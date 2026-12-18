import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';
import { computed, ref, shallowRef } from 'vue';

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

function setup(selected: PptxElement[]) {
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
	});
	return { wiring, updateElement, previewElement };
}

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
