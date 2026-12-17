/**
 * The presenter's ink and laser, mirrored onto the audience display. The
 * snapshot carries fractions of the SLIDE, so the mirror is drawn in the slide
 * frame: laid over a letterboxed display it drifted off the content it marks.
 */
import { mount } from '@vue/test-utils';
import {
	LASER_POINTER_DOT_SIZE_PX,
	PRESENTATION_MESSAGE_ORIGIN,
	PRESENTER_MIRROR_Z,
} from 'ooxml-ui/pptx';
import type { PresentationSnapshot, PresenterSessionChannel } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { nextTick } from 'vue';

import { ViewerPresenterSessionKey } from '../composables/presenter-session-host';
import PresentationInkMirror from './PresentationInkMirror.vue';
import PresentationMode from './PresentationMode.vue';

const pen = {
	id: 'a',
	slideIndex: 0,
	tool: 'pen' as const,
	color: '#000',
	width: 4,
	points: [
		{ x: 0, y: 0 },
		{ x: 1, y: 1 },
	],
};

function snapshot(overrides: Partial<PresentationSnapshot> = {}): PresentationSnapshot {
	return {
		slideIndex: 0,
		buildStep: 0,
		sequence: 1,
		blackout: 'none',
		paused: false,
		elapsedMs: 0,
		...overrides,
	};
}

describe('PresentationInkMirror', () => {
	it('mirrors the laser as a fixed-size dot placed by fraction of the slide', () => {
		const wrapper = mount(PresentationInkMirror, {
			props: {
				snapshot: snapshot({ pointer: { tool: 'laser', x: 0.25, y: 0.75, color: '#ef4444' } }),
			},
		});
		const dot = wrapper.find<HTMLElement>('[data-pptx-laser]').element;
		expect(dot.style.width).toBe(`${LASER_POINTER_DOT_SIZE_PX}px`);
		expect(dot.style.borderRadius).toBe('50%');
		expect(dot.style.left).toBe('25%');
		expect(dot.style.top).toBe('75%');
	});

	it('keeps mirrored ink a constant width in the stretched SVG, above the blackout', () => {
		const wrapper = mount(PresentationInkMirror, {
			props: { snapshot: snapshot({ inkStrokes: [pen] }) },
		});
		const path = wrapper.find('path');
		expect(path.attributes('vector-effect')).toBe('non-scaling-stroke');
		expect(path.attributes('stroke-width')).toBe('4');
		expect(path.attributes('d')).toBe('M 0 0 L 100 100');
		const layer = wrapper.find<HTMLElement>('[data-pptx-ink-mirror]').element;
		expect(layer.style.zIndex).toBe(String(PRESENTER_MIRROR_Z));
		expect(layer.style.pointerEvents).toBe('none');
	});

	it('draws nothing while Ctrl+M hides the markup', () => {
		const wrapper = mount(PresentationInkMirror, {
			props: { snapshot: snapshot({ inkStrokes: [pen], inkMarkupVisible: false }) },
		});
		expect(wrapper.find('[data-pptx-ink-mirror]').exists()).toBeFalsy();
	});
});

describe('audience display mirror placement', () => {
	let listeners: ((event: MessageEvent) => void)[];
	beforeEach(() => {
		listeners = [];
		vi.spyOn(document, 'hasFocus').mockReturnValue(true);
	});
	afterEach(() => {
		document.body.replaceChildren();
		window.history.replaceState(null, '', window.location.pathname);
		vi.restoreAllMocks();
	});

	it('draws the laser and ink in the letterboxed slide frame, not over the display', async () => {
		window.history.replaceState(null, '', '#pptx-audience&nonce=mirror-test');
		const channel: PresenterSessionChannel = {
			postMessage: vi.fn(),
			addEventListener: (_type, listener) => {
				listeners.push(listener);
			},
			removeEventListener: vi.fn(),
			close: vi.fn(),
		};
		const wrapper = mount(PresentationMode, {
			props: {
				slides: [{ id: 's1', rId: 'r1', elements: [] } as unknown as PptxSlide],
				// A 16:9 deck on a 4:3 window: the slide is letterboxed top and bottom.
				canvasSize: { width: 960, height: 540 },
				mediaDataUrls: new Map<string, string>(),
				startIndex: 0,
			},
			attachTo: document.body,
			global: {
				provide: {
					[ViewerPresenterSessionKey as symbol]: {
						options: () => ({ channel }),
						onHandoffError: vi.fn(),
					},
				},
			},
		});
		for (const listener of listeners) {
			listener(
				new MessageEvent('message', {
					data: {
						origin: PRESENTATION_MESSAGE_ORIGIN,
						type: 'presenter-state',
						sessionId: 'mirror-test',
						snapshot: snapshot({
							blackout: 'black',
							pointer: { tool: 'laser', x: 0.25, y: 0.75, color: '#ef4444' },
							inkStrokes: [pen],
						}),
					},
				}),
			);
		}
		await nextTick();

		const frame = document.querySelector<HTMLElement>('.pptx-vue-presentation-frame')!;
		expect(Number.parseFloat(frame.style.height)).toBeLessThan(window.innerHeight);
		const laser = document.querySelector<HTMLElement>('[data-pptx-laser]')!;
		expect(frame.contains(laser)).toBeTruthy();
		expect(laser.style.left).toBe('25%');
		expect(laser.style.top).toBe('75%');
		expect(frame.contains(document.querySelector('[data-pptx-ink-mirror] path'))).toBeTruthy();
		// The blank screen still covers the whole display, bars included.
		expect(frame.contains(document.querySelector('[data-pptx-blackout]'))).toBeFalsy();
		wrapper.unmount();
	});
});
