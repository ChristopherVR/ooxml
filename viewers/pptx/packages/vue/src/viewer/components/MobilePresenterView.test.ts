import { mount } from '@vue/test-utils';
import {
	createInitialPresentationSnapshot,
	MOBILE_PRESENTER_INK_CONTROLS,
	PRESENTATION_PEN_WIDTH,
} from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';

import type { CanvasSize } from '../types';
import MobilePresenterView from './MobilePresenterView.vue';

/**
 * The phone console obeys the DESKTOP console's navigation rules.
 *
 * `PresenterView.test.ts` pins those rules for the split-screen console:
 * Previous is dead only on the first slide, and Next is never dead, because
 * PowerPoint advances from the last slide to the end-of-show screen and then
 * out of the show. This layout was written against a near-duplicate helper
 * (`isLastSlide`) and disabled Next on the last slide, so the same deck
 * stranded a presenter on a phone and let them finish on a laptop.
 *
 * Both controls also carry `data-pptx-presenter-control`, the neutral contract
 * `e2e/presenter-view-parity.spec.ts` measures every binding through: without
 * it the phone console is invisible to the parity suite, which is how the
 * divergence survived a whole parity pass.
 */

const canvasSize: CanvasSize = { width: 960, height: 540 };

function makeSlide(id: string): PptxSlide {
	return { id, elements: [], backgroundColor: '#ffffff' } as unknown as PptxSlide;
}

function mountConsole(slides: PptxSlide[], currentSlideIndex: number) {
	return mount(MobilePresenterView, {
		props: {
			slides,
			currentSlideIndex,
			canvasSize,
			mediaDataUrls: new Map<string, string>(),
			presentationStartTime: null,
		},
		global: {
			mocks: { t: (key: string) => key },
		},
	});
}

function navButton(wrapper: ReturnType<typeof mountConsole>, id: string) {
	return wrapper.find(`[data-pptx-presenter-control="${id}"]`);
}

describe('the phone presenter console', () => {
	it('shows the session timer, which stands still while paused', async () => {
		const wrapper = mountConsole([makeSlide('a')], 0);
		await wrapper.setProps({
			timer: { elapsedMs: 65_000, paused: true, lastStartedAt: Date.now() - 30_000 },
		});
		expect(wrapper.text()).toContain('01:05');
	});

	it('disables Previous only on the first slide', () => {
		expect(
			navButton(mountConsole([makeSlide('a'), makeSlide('b')], 0), 'prev').attributes(),
		).toHaveProperty('disabled');
		expect(
			navButton(mountConsole([makeSlide('a'), makeSlide('b')], 1), 'prev').attributes('disabled'),
		).toBeUndefined();
	});

	it('never disables Next, including on the last slide', () => {
		const next = navButton(mountConsole([makeSlide('a'), makeSlide('b')], 1), 'next');
		expect(next.exists()).toBeTruthy();
		expect(next.attributes('disabled')).toBeUndefined();
	});

	it('never disables Next on a one-slide deck either', () => {
		// The predicate that was wrong, `isLastSlide(0, 1)`, is true here.
		expect(
			navButton(mountConsole([makeSlide('a')], 0), 'next').attributes('disabled'),
		).toBeUndefined();
	});
});

/**
 * The phone console draws. It had no ink capture at all, so a presenter on a
 * phone could arm nothing and the audience display had nothing to mirror. It
 * now carries the desktop strip's ink tools and captures on its slide box
 * through the shared `createPresenterInkInput`, like `PresenterStagePane`.
 */
describe('the phone presenter console ink', () => {
	function mountInk(snapshot: PresentationSnapshot) {
		return mount(MobilePresenterView, {
			props: {
				slides: [makeSlide('a')],
				currentSlideIndex: 0,
				canvasSize,
				mediaDataUrls: new Map<string, string>(),
				presentationStartTime: null,
				snapshot,
			},
			attachTo: document.body,
		});
	}
	const armed = (tool: 'pen' | 'laser'): PresentationSnapshot => ({
		...createInitialPresentationSnapshot(),
		pointer: { tool, x: 0.5, y: 0.5, color: '#00ff00' },
	});
	function stageOf(wrapper: ReturnType<typeof mountInk>): HTMLElement {
		const stage = wrapper.find<HTMLElement>('.pptx-vue-mpresenter-stage').element;
		vi.spyOn(stage, 'getBoundingClientRect').mockReturnValue(
			DOMRect.fromRect({ x: 100, y: 50, width: 400, height: 200 }),
		);
		return stage;
	}
	function pointer(type: string, x: number, y: number, buttons = 1): PointerEvent {
		return new PointerEvent(type, { bubbles: true, clientX: x, clientY: y, buttons, pointerId: 1 });
	}
	const patches = (wrapper: ReturnType<typeof mountInk>) =>
		(wrapper.emitted('update-snapshot') ?? []) as [Partial<PresentationSnapshot>][];

	afterEach(() => {
		document.body.replaceChildren();
		vi.restoreAllMocks();
	});

	it('draws a pen stroke measured against the slide box', () => {
		const wrapper = mountInk(armed('pen'));
		const stage = stageOf(wrapper);
		stage.dispatchEvent(pointer('pointerdown', 200, 100));
		stage.dispatchEvent(pointer('pointermove', 300, 150));
		stage.dispatchEvent(pointer('pointerup', 300, 150, 0));
		const strokes = patches(wrapper).at(-1)?.[0].inkStrokes;
		expect(strokes).toHaveLength(1);
		expect(strokes?.[0]).toMatchObject({
			tool: 'pen',
			color: '#00ff00',
			width: PRESENTATION_PEN_WIDTH,
			points: [
				{ x: 0.25, y: 0.25 },
				{ x: 0.5, y: 0.5 },
			],
		});
	});

	it('moves the laser and mirrors the snapshot ink on its slide', () => {
		const wrapper = mountInk({
			...armed('laser'),
			inkStrokes: [
				{
					id: 'i',
					slideIndex: 0,
					tool: 'pen',
					color: '#000',
					width: 3,
					points: [
						{ x: 0, y: 0 },
						{ x: 1, y: 1 },
					],
				},
			],
		});
		const stage = stageOf(wrapper);
		stage.dispatchEvent(pointer('pointermove', 200, 200, 0));
		expect(patches(wrapper).at(-1)?.[0].pointer).toMatchObject({
			tool: 'laser',
			x: 0.25,
			y: 0.75,
		});
		expect(stage.querySelector('[data-pptx-ink-mirror] path')).not.toBeNull();
		expect(stage.querySelector('[data-pptx-laser]')).not.toBeNull();
	});

	it('arms the tools from the desktop strip, limited to the ink tools', () => {
		const wrapper = mountInk(armed('pen'));
		const strip = wrapper.find('pptx-ui-presenter-console').element as HTMLElement;
		const ids = [
			...strip.shadowRoot!.querySelectorAll<HTMLElement>('[data-pptx-presenter-control]'),
		].map((node) => node.dataset.pptxPresenterControl);
		expect(ids).toStrictEqual([...MOBILE_PRESENTER_INK_CONTROLS]);
		const control = (id: string) =>
			strip.shadowRoot!.querySelector<HTMLButtonElement>(`[data-pptx-presenter-control="${id}"]`)!;
		expect(control('pen').getAttribute('aria-pressed')).toBe('true');
		control('highlighter').click();
		expect(patches(wrapper).at(-1)?.[0].pointer).toMatchObject({ tool: 'highlighter' });
		// Pressing the armed tool again puts it down, as on the desktop strip.
		control('pen').click();
		expect(patches(wrapper).at(-1)?.[0].pointer).toMatchObject({ tool: 'none' });
	});
});
