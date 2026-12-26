import { createInitialPresentationSnapshot } from 'ooxml-ui/pptx';
import type { PresentationSnapshot, ViewportClientSize } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { createTranslator } from '../i18n';
import { MOBILE_PRESENTER_CSS } from '../styles/mobile-presenter-css';
import { mountMobilePresenterView } from './mobile-presenter-view';

/**
 * Vanilla's phone presenter console. Vanilla used to show the split-screen
 * console on a phone, whose rail keeps a 260px minimum, so on a 412px phone
 * the current slide was about 150px wide. The single-column console fits the
 * slide to the screen (shared `mobilePresenterLayout`). The measured sizes
 * stand in for `observeViewportClientSize`: the console root, then its pane.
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
			onSize('pptxMpresenterMain' in element.dataset ? measured.pane : measured.host);
			return () => undefined;
		},
	};
});

const disposers: Array<() => void> = [];
afterEach(() => {
	for (const dispose of disposers.splice(0)) {
		dispose();
	}
	document.body.replaceChildren();
});

const slide = (id: string, notes = ''): PptxSlide =>
	({ id, rId: id, slideNumber: 1, elements: [], notes }) as unknown as PptxSlide;

function mountIn(host: ViewportClientSize, pane: ViewportClientSize) {
	measured.host = host;
	measured.pane = pane;
	const container = document.createElement('div');
	document.body.append(container);
	const scales: number[] = [];
	const updateSnapshot = vi.fn<(patch: Partial<PresentationSnapshot>) => void>();
	const move = vi.fn();
	const handle = mountMobilePresenterView({
		doc: document,
		t: createTranslator(),
		container,
		getSlides: () => [slide('s1', 'Speak slowly'), slide('s2')],
		getCurrent: () => 0,
		getSnapshot: () => createInitialPresentationSnapshot(),
		getElapsedMs: () => 65_000,
		canvasSize: () => ({ width: 960, height: 540 }),
		renderSlide: (_slide, scale) => {
			scales.push(scale);
			return document.createElement('div');
		},
		navigate: vi.fn(),
		move,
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
		updateSnapshot,
	});
	disposers.push(() => handle.dispose());
	const root = container.querySelector<HTMLElement>('[data-pptx-mpresenter-orientation]')!;
	const stage = handle.annotationStage;
	return {
		container,
		root,
		stage,
		scales,
		updateSnapshot,
		move,
		width: Number.parseFloat(stage.style.width),
		height: Number.parseFloat(stage.style.height),
	};
}

describe('vanilla phone presenter console', () => {
	it('lays a 412px portrait phone out in one column with the slide across the screen', () => {
		const { root, container, stage, width, height } = mountIn(
			{ width: 412, height: 839 },
			{ width: 412, height: 300 },
		);
		expect(root.dataset.pptxMpresenterOrientation).toBe('portrait');
		expect(root.style.display).toBe('');
		expect(stage.hasAttribute('data-pptx-presenter-slide')).toBeTruthy();
		expect(width).toBeCloseTo(412 - 24);
		expect(width / height).toBeCloseTo(960 / 540);
		expect(container.textContent).toContain('Speak slowly');
		expect(container.textContent).toContain('01:05');
		expect(container.querySelector('[data-pptx-presenter-control="prev"]')).not.toBeNull();
	});

	it('puts the slide beside the notes on a phone turned sideways, fitted to its height', () => {
		const { root, width, height, scales } = mountIn(
			{ width: 839, height: 412 },
			{ width: 700, height: 300 },
		);
		expect(root.dataset.pptxMpresenterOrientation).toBe('landscape');
		expect(root.style.display).toBe('grid');
		expect(height).toBeCloseTo(300 - 24);
		expect(width / height).toBeCloseTo(960 / 540);
		expect(scales).toContain(height / 540);
	});

	it('arms an ink tool from the strip and steps the show from its controls', () => {
		const { container, updateSnapshot, move } = mountIn(
			{ width: 412, height: 839 },
			{ width: 412, height: 300 },
		);
		container
			.querySelector('pptx-ui-presenter-console')!
			.dispatchEvent(new CustomEvent('presenter-console-request', { detail: { id: 'laser' } }));
		expect(updateSnapshot).toHaveBeenCalledWith({
			pointer: expect.objectContaining({ tool: 'laser' }),
		});
		container.querySelector<HTMLButtonElement>('[data-pptx-presenter-control="next"]')!.click();
		expect(move).toHaveBeenCalledWith(1);
	});

	it('gives the arrows of Previous and Next a size, or they fill the row', () => {
		expect(MOBILE_PRESENTER_CSS).toMatch(
			/\.pptxv-mpresenter-ctl svg \{[^}]*width: 18px; height: 18px/u,
		);
	});
});
