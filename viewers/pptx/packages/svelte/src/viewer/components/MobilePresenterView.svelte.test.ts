import { createInitialPresentationSnapshot, PRESENTATION_PEN_WIDTH } from 'ooxml-ui/pptx';
import type { PresentationSnapshot, ViewportClientSize } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import MobilePresenterView from './MobilePresenterView.svelte';

/**
 * Svelte's phone presenter console. Svelte used to show the split-screen
 * console on a phone, whose rail keeps a 260px minimum, so on a 412px phone the
 * current slide was about 150px wide. The single-column console fits the slide
 * to the screen (shared `mobilePresenterLayout`) and draws with the armed tool
 * into the session snapshot. The measured sizes stand in for
 * `observeViewportClientSize`: the console root, then its slide pane.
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
			onSize(element.hasAttribute('data-pptx-mpresenter-main') ? measured.pane : measured.host);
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

const slide = (id: string, notes = ''): PptxSlide =>
	({ id, rId: id, slideNumber: 1, elements: [], notes }) as unknown as PptxSlide;

function mountConsole(
	host: ViewportClientSize,
	pane: ViewportClientSize,
	snapshot: PresentationSnapshot = createInitialPresentationSnapshot(),
) {
	measured.host = host;
	measured.pane = pane;
	const onupdate = vi.fn();
	const onmove = vi.fn();
	const target = document.createElement('div');
	document.body.append(target);
	const instance = mount(MobilePresenterView, {
		target,
		props: {
			slides: [slide('s1', 'Speak slowly'), slide('s2')],
			current: 0,
			canvasSize: { width: 960, height: 540 },
			mediaDataUrls: new Map<string, string>(),
			timer: { elapsedMs: 65_000, paused: true, lastStartedAt: Date.now() },
			onmove,
			onexit: vi.fn(),
			snapshot,
			onupdate,
		},
	});
	cleanups.push(() => void unmount(instance));
	flushSync();
	const root = target.querySelector<HTMLElement>('[data-pptx-mpresenter-orientation]')!;
	const stage = target.querySelector<HTMLElement>('[data-pptx-presenter-slide]')!;
	return {
		target,
		root,
		stage,
		onupdate,
		onmove,
		width: Number.parseFloat(stage.style.width),
		height: Number.parseFloat(stage.style.height),
	};
}

function pointer(type: string, x: number, y: number, buttons = 1): PointerEvent {
	return new PointerEvent(type, { bubbles: true, clientX: x, clientY: y, buttons, pointerId: 1 });
}

describe('svelte phone presenter console', () => {
	it('lays a 412px portrait phone out in one column with the slide across the screen', () => {
		const { root, target, width, height } = mountConsole(
			{ width: 412, height: 839 },
			{ width: 412, height: 300 },
		);
		expect(root.dataset.pptxMpresenterOrientation).toBe('portrait');
		expect(root.style.display).toBe('');
		// The pane less its 12px padding on each side, with the deck's aspect.
		expect(width).toBeCloseTo(412 - 24);
		expect(width / height).toBeCloseTo(960 / 540);
		expect(target.textContent).toContain('Speak slowly');
		expect(target.querySelector('[data-pptx-presenter-control="prev"]')).not.toBeNull();
		expect(target.querySelector('[data-pptx-presenter-control="next"]')).not.toBeNull();
	});

	it('puts the slide beside the notes on a phone turned sideways, fitted to its height', () => {
		const { root, width, height } = mountConsole(
			{ width: 839, height: 412 },
			{ width: 700, height: 300 },
		);
		expect(root.dataset.pptxMpresenterOrientation).toBe('landscape');
		expect(root.style.display).toBe('grid');
		expect(height).toBeCloseTo(300 - 24);
		expect(width / height).toBeCloseTo(960 / 540);
	});

	it('arms an ink tool from the strip', () => {
		const { target, onupdate } = mountConsole(
			{ width: 412, height: 839 },
			{ width: 412, height: 300 },
		);
		const tools = target.querySelector('pptx-ui-presenter-console')!;
		tools.dispatchEvent(
			new CustomEvent('presenter-console-request', { detail: { id: 'pen' }, bubbles: true }),
		);
		expect(onupdate).toHaveBeenCalledWith({ pointer: expect.objectContaining({ tool: 'pen' }) });
	});

	it('draws a pen stroke into the snapshot, measured against the fitted slide', () => {
		const { stage, onupdate, width, height } = mountConsole(
			{ width: 412, height: 839 },
			{ width: 412, height: 300 },
			{
				...createInitialPresentationSnapshot(),
				pointer: { tool: 'pen', x: 0.5, y: 0.5, color: '#00ff00' },
			},
		);
		vi.spyOn(stage, 'getBoundingClientRect').mockReturnValue(
			DOMRect.fromRect({ x: 12, y: 80, width, height }),
		);
		stage.dispatchEvent(pointer('pointerdown', 12 + width * 0.25, 80 + height * 0.5));
		stage.dispatchEvent(pointer('pointermove', 12 + width * 0.75, 80 + height * 0.25));
		stage.dispatchEvent(pointer('pointerup', 12 + width * 0.75, 80 + height * 0.25, 0));
		const last = onupdate.mock.calls.at(-1)?.[0] as Partial<PresentationSnapshot>;
		const stroke = last.inkStrokes?.[0];
		expect(stroke).toMatchObject({ tool: 'pen', width: PRESENTATION_PEN_WIDTH });
		expect(stroke?.points[0]?.x).toBeCloseTo(0.25);
		expect(stroke?.points[0]?.y).toBeCloseTo(0.5);
		expect(stroke?.points[1]?.x).toBeCloseTo(0.75);
		expect(stroke?.points[1]?.y).toBeCloseTo(0.25);
	});

	it('moves the laser and shows the snapshot ink and laser on its own slide', () => {
		const { stage, onupdate } = mountConsole(
			{ width: 412, height: 839 },
			{ width: 412, height: 300 },
			{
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
			},
		);
		vi.spyOn(stage, 'getBoundingClientRect').mockReturnValue(
			DOMRect.fromRect({ x: 0, y: 0, width: 400, height: 200 }),
		);
		stage.dispatchEvent(pointer('pointerdown', 100, 150));
		expect(onupdate).toHaveBeenCalledWith({
			pointer: expect.objectContaining({ tool: 'laser', x: 0.25, y: 0.75 }),
		});
		expect(stage.querySelector('[data-pptx-ink-mirror] path')).not.toBeNull();
		expect(stage.querySelector('[data-pptx-laser]')).not.toBeNull();
	});

	it('shows the session timer, which stands still while paused', () => {
		const { target } = mountConsole({ width: 390, height: 844 }, { width: 390, height: 300 });
		expect(target.textContent).toContain('01:05');
	});
});
