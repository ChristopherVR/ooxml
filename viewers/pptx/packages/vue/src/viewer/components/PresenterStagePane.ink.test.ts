/**
 * The presenter console's current-slide pane draws with the armed tool into the
 * session snapshot (which the audience mirrors). The Vue console used to arm
 * the pen and then draw nothing, so the audience had no ink to mirror.
 */
import { mount } from '@vue/test-utils';
import { createInitialPresentationSnapshot, PRESENTATION_PEN_WIDTH } from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';

import PresenterStagePane from './PresenterStagePane.vue';

function mountPane(snapshot: PresentationSnapshot) {
	return mount(PresenterStagePane, {
		props: {
			slide: { id: 's1', elements: [] } as unknown as PptxSlide,
			canvasSize: { width: 960, height: 540 },
			mediaDataUrls: new Map<string, string>(),
			slideNumber: 1,
			slideCount: 1,
			advancesOnClick: false,
			snapshot,
		},
		attachTo: document.body,
	});
}

function pointer(type: string, x: number, y: number, buttons = 1): PointerEvent {
	return new PointerEvent(type, { bubbles: true, clientX: x, clientY: y, buttons, pointerId: 1 });
}

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

describe('presenter console ink', () => {
	it('draws a pen stroke measured against the slide box', async () => {
		const wrapper = mountPane({
			...createInitialPresentationSnapshot(),
			pointer: { tool: 'pen', x: 0.5, y: 0.5, color: '#00ff00' },
		});
		const stage = wrapper.find<HTMLElement>('.pptx-vue-presenter-stage').element;
		vi.spyOn(stage, 'getBoundingClientRect').mockReturnValue(
			DOMRect.fromRect({ x: 100, y: 50, width: 400, height: 200 }),
		);
		stage.dispatchEvent(pointer('pointerdown', 200, 100));
		stage.dispatchEvent(pointer('pointermove', 300, 150));
		stage.dispatchEvent(pointer('pointerup', 300, 150, 0));
		const patches = wrapper.emitted('update-snapshot') as [Partial<PresentationSnapshot>][];
		const strokes = patches.at(-1)?.[0].inkStrokes;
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

	it('moves the mirrored laser and shows the snapshot ink in the pane', () => {
		const wrapper = mountPane({
			...createInitialPresentationSnapshot(),
			pointer: { tool: 'laser', x: 0.5, y: 0.5, color: '#ef4444' },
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
		const stage = wrapper.find<HTMLElement>('.pptx-vue-presenter-stage').element;
		vi.spyOn(stage, 'getBoundingClientRect').mockReturnValue(
			DOMRect.fromRect({ x: 0, y: 0, width: 400, height: 200 }),
		);
		stage.dispatchEvent(pointer('pointermove', 100, 150, 0));
		const patches = wrapper.emitted('update-snapshot') as [Partial<PresentationSnapshot>][];
		expect(patches.at(-1)?.[0].pointer).toMatchObject({ tool: 'laser', x: 0.25, y: 0.75 });
		expect(stage.querySelector('[data-pptx-ink-mirror] path')).not.toBeNull();
		expect(stage.querySelector('[data-pptx-laser]')).not.toBeNull();
	});
});
