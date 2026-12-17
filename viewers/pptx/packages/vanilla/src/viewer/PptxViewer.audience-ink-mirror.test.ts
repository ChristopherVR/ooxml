import { PRESENTATION_MESSAGE_ORIGIN } from 'ooxml-ui/pptx';
import type { PresentationSnapshot, PresenterSessionChannel } from 'ooxml-ui/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { createPptxViewer } from './PptxViewer';
import type { PptxViewer } from './PptxViewer';

/**
 * The audience display draws the presenter's laser and ink inside the stage
 * wrap, the box the slide is drawn in. The snapshot holds fractions of the
 * slide; painted on the chrome root, a letterboxed slide put the dot beside
 * what the presenter pointed at. A stage rebuild must not drop the mirror.
 */
let active: PptxViewer[] = [];

async function deck(): Promise<Uint8Array> {
	const { PptxHandler } = await import('pptx-viewer-core');
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 2 });
	const bytes = await handler.save(data.slides);
	handler.dispose();
	return bytes;
}

afterEach(async () => {
	for (const viewer of active) {
		viewer.destroy();
	}
	active = [];
	document.body.replaceChildren();
	window.history.replaceState(null, '', window.location.pathname);
	await new Promise<void>((resolve) => {
		setTimeout(resolve, 0);
	});
});

describe('audience ink and laser mirror', () => {
	it('paints in the stage wrap and survives a stage rebuild', async () => {
		window.history.replaceState(null, '', '#pptx-audience&nonce=mirror-test');
		const listeners: ((event: MessageEvent) => void)[] = [];
		const channel: PresenterSessionChannel = {
			postMessage: vi.fn(),
			addEventListener: (_type, listener) => {
				listeners.push(listener);
			},
			removeEventListener: vi.fn(),
			close: vi.fn(),
		};
		const container = document.createElement('div');
		document.body.appendChild(container);
		const viewer = createPptxViewer(container, { presenterSession: { channel } }) as PptxViewer;
		active.push(viewer);
		await viewer.loadFile(await deck());
		viewer.store.set({ presenting: true, currentSlide: 0 });

		const snapshot: PresentationSnapshot = {
			slideIndex: 0,
			buildStep: 0,
			sequence: 2,
			blackout: 'black',
			paused: false,
			elapsedMs: 0,
			pointer: { tool: 'laser', x: 0.25, y: 0.75, color: '#ef4444' },
			inkStrokes: [
				{
					id: 's1',
					slideIndex: 0,
					tool: 'pen',
					color: '#f00',
					width: 3,
					points: [
						{ x: 0.1, y: 0.1 },
						{ x: 0.9, y: 0.9 },
					],
				},
			],
		};
		for (const listener of listeners) {
			listener(
				new MessageEvent('message', {
					data: {
						origin: PRESENTATION_MESSAGE_ORIGIN,
						type: 'presenter-state',
						sessionId: 'mirror-test',
						snapshot,
					},
				}),
			);
		}
		await new Promise<void>((resolve) => {
			setTimeout(resolve, 0);
		});

		const stageWrap = container.querySelector<HTMLElement>('.pptxv-stage-wrap')!;
		const laser = container.querySelector<HTMLElement>('[data-pptx-laser]');
		expect(laser).not.toBeNull();
		expect(stageWrap.contains(laser)).toBeTruthy();
		expect(laser?.style.left).toBe('25%');
		expect(stageWrap.querySelector('[data-pptx-ink-mirror] path')).not.toBeNull();
		const blackout = container.querySelector('[data-pptx-blackout]');
		expect(blackout).not.toBeNull();
		expect(stageWrap.contains(blackout)).toBeFalsy();

		// A stage rebuild replaces the stage wrap's children.
		viewer.store.set({ currentSlide: 1 });
		viewer.store.set({ currentSlide: 0 });
		await new Promise<void>((resolve) => {
			setTimeout(resolve, 0);
		});
		expect(stageWrap.querySelector('[data-pptx-laser]')).not.toBeNull();
	});
});
