import { createInitialPresentationSnapshot, PRESENTATION_PEN_WIDTH } from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import PresenterStage from './PresenterStage.svelte';

/**
 * The presenter console's current-slide pane draws with the armed tool into the
 * session snapshot (which the audience mirrors). The Svelte console used to arm
 * the pen and then draw nothing, so the audience had no ink to mirror.
 */
const cleanups: Array<() => void> = [];
afterEach(() => {
	for (const cleanup of cleanups.splice(0)) {
		cleanup();
	}
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

function mountStage(snapshot: PresentationSnapshot, onupdate = vi.fn()) {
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
			snapshot,
			onupdate,
		},
	});
	cleanups.push(() => void unmount(instance));
	flushSync();
	const frame = target.querySelector<HTMLElement>('.pptx-svelte-presenter-frame')!;
	return { frame, onupdate };
}

function pointer(type: string, x: number, y: number, buttons = 1): PointerEvent {
	return new PointerEvent(type, { bubbles: true, clientX: x, clientY: y, buttons, pointerId: 1 });
}

describe('presenter console ink', () => {
	it('draws a pen stroke measured against the slide frame', () => {
		const { frame, onupdate } = mountStage({
			...createInitialPresentationSnapshot(),
			pointer: { tool: 'pen', x: 0.5, y: 0.5, color: '#00ff00' },
		});
		vi.spyOn(frame, 'getBoundingClientRect').mockReturnValue(
			DOMRect.fromRect({ x: 100, y: 50, width: 400, height: 200 }),
		);
		frame.dispatchEvent(pointer('pointerdown', 200, 100));
		frame.dispatchEvent(pointer('pointermove', 300, 150));
		frame.dispatchEvent(pointer('pointerup', 300, 150, 0));
		const last = onupdate.mock.calls.at(-1)?.[0] as Partial<PresentationSnapshot>;
		expect(last.inkStrokes?.[0]).toMatchObject({
			tool: 'pen',
			width: PRESENTATION_PEN_WIDTH,
			points: [
				{ x: 0.25, y: 0.25 },
				{ x: 0.5, y: 0.5 },
			],
		});
	});

	it('shows the snapshot ink and laser in the pane', () => {
		const { frame } = mountStage({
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
		expect(frame.querySelector('[data-pptx-ink-mirror] path')).not.toBeNull();
		expect(frame.querySelector('[data-pptx-laser]')).not.toBeNull();
	});
});
