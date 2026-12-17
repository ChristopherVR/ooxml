import { createInitialPresentationSnapshot, PRESENTER_LAYOUT_METRICS } from 'ooxml-ui/pptx';
import type { ViewportClientSize } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { createTranslator } from '../i18n';
import { mountPresenterView } from './presenter-view';

/**
 * The console's current slide fits its pane, and refits when the pane changes.
 *
 * Vanilla has no phone layout: a phone gets this split-screen console. Its slide
 * was fitted once, when the slide changed, so turning the phone left it sized
 * for the old pane and cut off. It now fits through the shared
 * `presenterConsoleSlideFit` every console uses and refits on every resize. The
 * pane's size stands in for `observeViewportClientSize`.
 */
const pane = vi.hoisted(() => ({
	report: (_size: { width: number; height: number }) => undefined as void,
	initial: { width: 0, height: 0 },
}));

vi.mock(import('ooxml-ui/pptx'), async (importOriginal) => {
	const actual = await importOriginal();
	return {
		...actual,
		observeViewportClientSize: (
			_element: HTMLElement,
			onSize: (size: ViewportClientSize) => void,
		) => {
			pane.report = onSize;
			onSize(pane.initial);
			return () => undefined;
		},
	};
});

const m = PRESENTER_LAYOUT_METRICS;
const disposers: Array<() => void> = [];
afterEach(() => {
	for (const dispose of disposers.splice(0)) {
		dispose();
	}
	document.body.replaceChildren();
});

function mountIn(initial: ViewportClientSize) {
	pane.initial = initial;
	const container = document.createElement('div');
	document.body.append(container);
	const scales: number[] = [];
	const handle = mountPresenterView({
		doc: document,
		t: createTranslator(),
		container,
		getSlides: () => [{ id: 's1', rId: 'r1', slideNumber: 1, elements: [] } as PptxSlide],
		getCurrent: () => 0,
		getSnapshot: () => createInitialPresentationSnapshot(),
		getElapsedMs: () => 0,
		canvasSize: () => ({ width: 1280, height: 720 }),
		renderSlide: (_slide, scale) => {
			scales.push(scale);
			return document.createElement('div');
		},
		navigate: vi.fn(),
		move: vi.fn(),
		isAudienceOpen: () => false,
		toggleTimer: vi.fn(),
		resetTimer: vi.fn(),
		stepZoom: vi.fn(),
		resetZoom: vi.fn(),
		setPointerTool: vi.fn(),
		setBlackout: vi.fn(),
		toggleCaptions: vi.fn(),
		toggleAudience: vi.fn(),
		swapDisplays: vi.fn(),
		end: vi.fn(),
	});
	disposers.push(() => handle.dispose());
	const frame = handle.annotationStage;
	return {
		scales,
		box: () => ({
			width: Number.parseFloat(frame.style.width),
			height: Number.parseFloat(frame.style.height),
		}),
	};
}

describe('vanilla presenter slide fit', () => {
	it('fits the narrow pane a phone leaves, with the deck aspect', () => {
		const { scales, box } = mountIn({ width: 300, height: 500 });
		expect(scales.at(-1)).toBeCloseTo((300 - m.mainPadding * 2) / 1280);
		expect(box().width).toBeLessThanOrEqual(300 - m.mainPadding * 2 + 1);
		expect(box().width / box().height).toBeCloseTo(1280 / 720, 1);
	});

	it('refits when the pane is resized, as when a phone turns', () => {
		const { scales, box } = mountIn({ width: 300, height: 500 });
		pane.report({ width: 900, height: 300 });
		expect(scales.at(-1)).toBeCloseTo((300 - m.mainPadding * 2 - m.mainLabelAllowance) / 720);
		expect(box().height).toBeCloseTo(300 - m.mainPadding * 2 - m.mainLabelAllowance, 0);
	});
});
