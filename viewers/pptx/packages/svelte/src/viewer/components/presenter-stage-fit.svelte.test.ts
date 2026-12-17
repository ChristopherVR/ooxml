import { createInitialPresentationSnapshot, PRESENTER_LAYOUT_METRICS } from 'ooxml-ui/pptx';
import type { PresentationSnapshot, ViewportClientSize } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import PresenterStage from './PresenterStage.svelte';

/**
 * The console's current slide fits its pane.
 *
 * Svelte has no phone layout: a phone gets this split-screen console, whose
 * slide was drawn in a fixed 760 x 460 box, so the narrow pane cut it off. It
 * now fits the measured pane (shared `presenterConsoleSlideFit`) with the deck's
 * aspect ratio. The pane's size stands in for `observeViewportClientSize`.
 */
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

const cleanups: Array<() => void> = [];
afterEach(() => {
	for (const cleanup of cleanups.splice(0)) {
		cleanup();
	}
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const m = PRESENTER_LAYOUT_METRICS;

function mountIn(pane: ViewportClientSize, onupdate = vi.fn()) {
	measured.pane = pane;
	const target = document.createElement('div');
	document.body.append(target);
	const instance = mount(PresenterStage, {
		target,
		props: {
			slide: { id: 's1', elements: [] } as unknown as PptxSlide,
			current: 0,
			total: 1,
			canvasSize: { width: 960, height: 540 },
			mediaDataUrls: new Map<string, string>(),
			zoom: undefined,
			advances: false,
			onadvance: vi.fn(),
			snapshot: {
				...createInitialPresentationSnapshot(),
				pointer: { tool: 'pen', x: 0.5, y: 0.5, color: '#00ff00' },
			} satisfies PresentationSnapshot,
			onupdate,
		},
	});
	cleanups.push(() => void unmount(instance));
	flushSync();
	const frame = target.querySelector<HTMLElement>('.pptx-svelte-presenter-frame')!;
	return {
		frame,
		onupdate,
		width: Number.parseFloat(frame.style.width),
		height: Number.parseFloat(frame.style.height),
	};
}

describe('presenter console slide fit', () => {
	it('fits the narrow pane a 360px phone leaves, with the deck aspect', () => {
		const { width, height } = mountIn({ width: 300, height: 500 });
		expect(width).toBeCloseTo(300 - m.mainPadding * 2);
		expect(width / height).toBeCloseTo(960 / 540);
	});

	it('fits a short pane by its height', () => {
		const { width, height } = mountIn({ width: 900, height: 300 });
		expect(height).toBeCloseTo(300 - m.mainPadding * 2 - m.mainLabelAllowance);
		expect(width / height).toBeCloseTo(960 / 540);
	});

	it('maps an ink point to the same fraction of the fitted slide', () => {
		const { frame, onupdate, width, height } = mountIn({ width: 300, height: 500 });
		vi.spyOn(frame, 'getBoundingClientRect').mockReturnValue(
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
		frame.dispatchEvent(at('pointerdown', 0.25, 0.5));
		frame.dispatchEvent(at('pointermove', 0.75, 0.25));
		frame.dispatchEvent(at('pointerup', 0.75, 0.25, 0));
		const last = onupdate.mock.calls.at(-1)?.[0] as Partial<PresentationSnapshot>;
		const points = last.inkStrokes?.[0]?.points ?? [];
		expect(points[0]?.x).toBeCloseTo(0.25);
		expect(points[0]?.y).toBeCloseTo(0.5);
		expect(points[1]?.x).toBeCloseTo(0.75);
		expect(points[1]?.y).toBeCloseTo(0.25);
	});
});
