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
