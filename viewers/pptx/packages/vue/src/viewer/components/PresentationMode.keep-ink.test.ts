/** Leaving a slide show that has ink: the question must be on screen, above the show. */
import { mount } from '@vue/test-utils';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, expect, it, vi } from 'vitest';
import { computed, nextTick } from 'vue';

import PresentationMode from './PresentationMode.vue';

vi.mock('../composables/usePresentationAnnotations', async (importOriginal) => {
	const actual = await importOriginal<typeof import('../composables/usePresentationAnnotations')>();
	return {
		...actual,
		usePresentationAnnotations: (
			...args: Parameters<typeof actual.usePresentationAnnotations>
		) => ({
			...actual.usePresentationAnnotations(...args),
			hasAnyAnnotations: computed(() => true),
		}),
	};
});

const original = Object.getOwnPropertyDescriptor(document, 'fullscreenElement');
afterEach(() => {
	if (original) {
		Object.defineProperty(document, 'fullscreenElement', original);
	} else {
		Reflect.deleteProperty(document, 'fullscreenElement');
	}
	Reflect.deleteProperty(document, 'exitFullscreen');
	document.body.replaceChildren();
});

it('leaves full screen and goes below the question about the ink', async () => {
	const wrapper = mount(PresentationMode, {
		props: {
			slides: [{ id: 'a', elements: [] } as unknown as PptxSlide],
			canvasSize: { width: 960, height: 540 },
			mediaDataUrls: new Map<string, string>(),
			startIndex: 0,
		},
		attachTo: document.body,
	});
	const show = document.querySelector('.pptx-vue-presentation')!;
	const exitFullscreen = vi.fn(async () => undefined);
	Object.defineProperty(document, 'fullscreenElement', { configurable: true, get: () => show });
	Object.defineProperty(document, 'exitFullscreen', { configurable: true, value: exitFullscreen });

	expect(show.classList.contains('is-asking')).toBe(false);
	window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
	await nextTick();
	expect(exitFullscreen).toHaveBeenCalledOnce();
	expect(show.classList.contains('is-asking')).toBe(true);
	expect(document.querySelector('[aria-modal="true"]')).not.toBeNull();
	expect(wrapper.emitted('close')).toBeUndefined();
	wrapper.unmount();
});

it('asks nothing about ink that a read-only deck cannot keep', async () => {
	const wrapper = mount(PresentationMode, {
		props: {
			slides: [{ id: 'a', elements: [] } as unknown as PptxSlide],
			canvasSize: { width: 960, height: 540 },
			mediaDataUrls: new Map<string, string>(),
			startIndex: 0,
			canKeepInk: false,
		},
		attachTo: document.body,
	});
	window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
	await nextTick();
	expect(document.querySelector('[aria-modal="true"]')).toBeNull();
	expect(wrapper.emitted('close')).toHaveLength(1);
	wrapper.unmount();
});
