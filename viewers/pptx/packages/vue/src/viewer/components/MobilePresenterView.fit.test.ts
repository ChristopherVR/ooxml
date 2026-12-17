import { mount } from '@vue/test-utils';
import { createInitialPresentationSnapshot, MOBILE_PRESENTER_MAIN_PADDING } from 'ooxml-ui/pptx';
import type { PresentationSnapshot, ViewportClientSize } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { nextTick } from 'vue';

import type { CanvasSize } from '../types';
import MobilePresenterView from './MobilePresenterView.vue';
import SlideStage from './SlideStage.vue';

/**
 * The phone console's slide fits the phone.
 *
 * It was drawn 640px wide on any screen, so a 360px phone cut the slide off at
 * both edges. It now fits the pane the layout gives it, keeping the deck's
 * aspect ratio (shared `mobilePresenterLayout`), and in landscape it also fits
 * the height, beside the notes. The layout measures through the shared
 * `observeViewportClientSize`, stood in here with the sizes a phone reports.
 */
const measured = vi.hoisted(() => ({
	host: { width: 0, height: 0 },
	pane: { width: 0, height: 0 },
}));

vi.mock(import('ooxml-ui/pptx'), async (importOriginal) => {
	const actual = await importOriginal();
	return {
		...actual,
		observeViewportClientSize: (
			element: HTMLElement,
			onSize: (size: ViewportClientSize) => void,
		) => {
			onSize(
				element.classList.contains('pptx-vue-mpresenter-main') ? measured.pane : measured.host,
			);
			return () => undefined;
		},
	};
});

const canvasSize: CanvasSize = { width: 960, height: 540 };
const PAD = MOBILE_PRESENTER_MAIN_PADDING * 2;

async function mountAt(
	host: ViewportClientSize,
	pane: ViewportClientSize,
	snapshot?: PresentationSnapshot,
) {
	measured.host = host;
	measured.pane = pane;
	const wrapper = mount(MobilePresenterView, {
		props: {
			slides: [{ id: 'a', elements: [], backgroundColor: '#ffffff' } as unknown as PptxSlide],
			currentSlideIndex: 0,
			canvasSize,
			mediaDataUrls: new Map<string, string>(),
			presentationStartTime: null,
			...(snapshot ? { snapshot } : {}),
		},
		attachTo: document.body,
	});
	await nextTick();
	await nextTick();
	return wrapper;
}

function stageOf(wrapper: Awaited<ReturnType<typeof mountAt>>): HTMLElement {
	return wrapper.find<HTMLElement>('.pptx-vue-mpresenter-stage').element;
}

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

describe('the phone presenter slide fit', () => {
	it('fits a 360px-wide phone in portrait with the deck aspect', async () => {
		const wrapper = await mountAt({ width: 360, height: 740 }, { width: 360, height: 213 });
		const root = wrapper.find<HTMLElement>('.pptx-vue-mpresenter').element;
		expect(root.dataset.pptxMpresenterOrientation).toBe('portrait');
		const stage = stageOf(wrapper);
		const width = Number.parseFloat(stage.style.width);
		const height = Number.parseFloat(stage.style.height);
		expect(width).toBeCloseTo(360 - PAD);
		expect(width).toBeLessThanOrEqual(360);
		expect(width / height).toBeCloseTo(960 / 540);
		expect(wrapper.findComponent(SlideStage).props('scale')).toBeCloseTo((360 - PAD) / 960);
	});

	it('fits the height in landscape, beside the notes', async () => {
		const wrapper = await mountAt({ width: 740, height: 360 }, { width: 600, height: 296 });
		const root = wrapper.find<HTMLElement>('.pptx-vue-mpresenter').element;
		expect(root.dataset.pptxMpresenterOrientation).toBe('landscape');
		expect(root.style.display).toBe('grid');
		const stage = stageOf(wrapper);
		expect(Number.parseFloat(stage.style.height)).toBeCloseTo(296 - PAD);
		expect(Number.parseFloat(stage.style.width)).toBeLessThanOrEqual(600 - PAD);
		expect(
			Number.parseFloat(stage.style.width) / Number.parseFloat(stage.style.height),
		).toBeCloseTo(960 / 540);
	});

	it('maps an ink point to the same fraction of the fitted slide', async () => {
		const wrapper = await mountAt(
			{ width: 360, height: 740 },
			{ width: 360, height: 213 },
			{
				...createInitialPresentationSnapshot(),
				pointer: { tool: 'pen', x: 0.5, y: 0.5, color: '#00ff00' },
			},
		);
		const stage = stageOf(wrapper);
		const width = Number.parseFloat(stage.style.width);
		const height = Number.parseFloat(stage.style.height);
		vi.spyOn(stage, 'getBoundingClientRect').mockReturnValue(
			DOMRect.fromRect({ x: 12, y: 120, width, height }),
		);
		const at = (type: string, fx: number, fy: number, buttons = 1) =>
			new PointerEvent(type, {
				bubbles: true,
				clientX: 12 + width * fx,
				clientY: 120 + height * fy,
				buttons,
				pointerId: 1,
			});
		stage.dispatchEvent(at('pointerdown', 0.25, 0.5));
		stage.dispatchEvent(at('pointermove', 0.75, 0.25));
		stage.dispatchEvent(at('pointerup', 0.75, 0.25, 0));
		const emitted = (wrapper.emitted('update-snapshot') ?? []) as [Partial<PresentationSnapshot>][];
		const points = emitted.at(-1)?.[0].inkStrokes?.[0]?.points ?? [];
		expect(points).toHaveLength(2);
		expect(points[0]?.x).toBeCloseTo(0.25);
		expect(points[0]?.y).toBeCloseTo(0.5);
		expect(points[1]?.x).toBeCloseTo(0.75);
		expect(points[1]?.y).toBeCloseTo(0.25);
	});
});
