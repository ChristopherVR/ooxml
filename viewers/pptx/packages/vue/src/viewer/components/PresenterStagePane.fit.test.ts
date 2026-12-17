/**
 * The console's current slide fits its pane.
 *
 * It was drawn in a fixed 760 x 460 box, so a narrow pane (Vue shows this
 * console from 768px wide) cut it off. It now fits the measured pane (shared
 * `presenterConsoleSlideFit`) with the deck's aspect ratio, as React's console
 * does. The pane's size stands in for `observeViewportClientSize`.
 */
import { mount } from '@vue/test-utils';
import { createInitialPresentationSnapshot, PRESENTER_LAYOUT_METRICS } from 'ooxml-ui/pptx';
import type { PresentationSnapshot, ViewportClientSize } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { nextTick } from 'vue';

import PresenterStagePane from './PresenterStagePane.vue';
import SlideStage from './SlideStage.vue';

const measured = vi.hoisted(() => ({ pane: { width: 0, height: 0 } }));

vi.mock(import('ooxml-ui/pptx'), async (importOriginal) => {
	const actual = await importOriginal();
	return {
		...actual,
		observeViewportClientSize: (
			_element: HTMLElement,
			onSize: (size: ViewportClientSize) => void,
		) => {
			onSize(measured.pane);
			return () => undefined;
		},
	};
});

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const m = PRESENTER_LAYOUT_METRICS;

async function mountIn(pane: ViewportClientSize) {
	measured.pane = pane;
	const wrapper = mount(PresenterStagePane, {
		props: {
			slide: { id: 's1', elements: [] } as unknown as PptxSlide,
			canvasSize: { width: 960, height: 540 },
			mediaDataUrls: new Map<string, string>(),
			slideNumber: 1,
			slideCount: 1,
			advancesOnClick: false,
			snapshot: {
				...createInitialPresentationSnapshot(),
				pointer: { tool: 'pen', x: 0.5, y: 0.5, color: '#00ff00' },
			} satisfies PresentationSnapshot,
		},
		attachTo: document.body,
	});
	await nextTick();
	await nextTick();
	const stage = wrapper.find<HTMLElement>('.pptx-vue-presenter-stage').element;
	return {
		wrapper,
		stage,
		width: Number.parseFloat(stage.style.width),
		height: Number.parseFloat(stage.style.height),
	};
}

describe('presenter console slide fit', () => {
	it('fits a narrow pane with the deck aspect', async () => {
		const { wrapper, width, height } = await mountIn({ width: 300, height: 500 });
		expect(width).toBeCloseTo(300 - m.mainPadding * 2);
		expect(width / height).toBeCloseTo(960 / 540);
		expect(wrapper.findComponent(SlideStage).props('scale')).toBeCloseTo(width / 960);
	});

	it('fits a short pane by its height', async () => {
		const { width, height } = await mountIn({ width: 900, height: 300 });
		expect(height).toBeCloseTo(300 - m.mainPadding * 2 - m.mainLabelAllowance);
		expect(width / height).toBeCloseTo(960 / 540);
	});

	it('maps an ink point to the same fraction of the fitted slide', async () => {
		const { wrapper, stage, width, height } = await mountIn({ width: 300, height: 500 });
		vi.spyOn(stage, 'getBoundingClientRect').mockReturnValue(
			DOMRect.fromRect({ x: 24, y: 40, width, height }),
		);
		const at = (type: string, fx: number, fy: number, buttons = 1) =>
			new PointerEvent(type, {
				bubbles: true,
				clientX: 24 + width * fx,
				clientY: 40 + height * fy,
				buttons,
				pointerId: 1,
			});
		stage.dispatchEvent(at('pointerdown', 0.25, 0.5));
		stage.dispatchEvent(at('pointermove', 0.75, 0.25));
		stage.dispatchEvent(at('pointerup', 0.75, 0.25, 0));
		const emitted = (wrapper.emitted('update-snapshot') ?? []) as [Partial<PresentationSnapshot>][];
		const points = emitted.at(-1)?.[0].inkStrokes?.[0]?.points ?? [];
		expect(points[0]?.x).toBeCloseTo(0.25);
		expect(points[0]?.y).toBeCloseTo(0.5);
		expect(points[1]?.x).toBeCloseTo(0.75);
		expect(points[1]?.y).toBeCloseTo(0.25);
	});
});
