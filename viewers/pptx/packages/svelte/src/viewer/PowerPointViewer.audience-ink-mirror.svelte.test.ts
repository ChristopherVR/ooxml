import { PRESENTATION_MESSAGE_ORIGIN } from 'ooxml-ui/pptx';
import type { PresentationSnapshot, PresenterSessionChannel } from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import PowerPointViewer from './PowerPointViewer.svelte';

/**
 * The audience display draws the presenter's laser and ink inside the slide's
 * rendered box. The snapshot holds fractions of the slide, so a mirror over a
 * letterboxed display put the dot beside what the presenter pointed at. Svelte
 * also drew no ink at all on the audience display before.
 */
async function sampleDeck(): Promise<Uint8Array> {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 2 });
	try {
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}

const cleanups: Array<() => void> = [];
afterEach(() => {
	for (const cleanup of cleanups.splice(0)) {
		cleanup();
	}
	window.location.hash = '';
	document.body.replaceChildren();
	localStorage.clear();
	vi.restoreAllMocks();
});

describe('audience ink and laser mirror', () => {
	it('draws them in the slide box, not over the display', async () => {
		window.location.hash = '#pptx-audience&nonce=mirror-1';
		const listeners: ((event: MessageEvent) => void)[] = [];
		const channel: PresenterSessionChannel = {
			postMessage: vi.fn(),
			addEventListener: (_type, listener) => {
				listeners.push(listener);
			},
			removeEventListener: vi.fn(),
			close: vi.fn(),
		};
		const deck = await sampleDeck();
		const onload = vi.fn();
		const target = document.createElement('div');
		document.body.append(target);
		const instance = mount(PowerPointViewer, {
			target,
			props: { presenterSession: { loadDeck: async () => deck, channel }, onload },
		});
		cleanups.push(() => void unmount(instance));
		await vi.waitFor(() => expect(onload).toHaveBeenCalledOnce(), { timeout: 15000 });
		flushSync();

		const snapshot: PresentationSnapshot = {
			slideIndex: 0,
			buildStep: 0,
			sequence: 3,
			blackout: 'black',
			paused: false,
			elapsedMs: 0,
			pointer: { tool: 'laser', x: 0.25, y: 0.75, color: '#ef4444' },
			inkStrokes: [
				{
					id: 's1',
					slideIndex: 0,
					tool: 'pen',
					color: '#ff0000',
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
						sessionId: 'mirror-1',
						snapshot,
					},
				}),
			);
		}
		flushSync();
		await vi.waitFor(() => expect(document.querySelector('[data-pptx-laser]')).not.toBeNull());

		const slideBox = document.querySelector<HTMLElement>('.pptx-svelte-stage-holder')!;
		const laser = document.querySelector<HTMLElement>('[data-pptx-laser]')!;
		expect(slideBox.contains(laser)).toBeTruthy();
		expect(laser.style.left).toBe('25%');
		expect(laser.style.top).toBe('75%');
		expect(slideBox.contains(document.querySelector('[data-pptx-ink-mirror] path'))).toBeTruthy();
		// The blank screen still covers the whole display, bars included.
		const blackout = document.querySelector('[data-pptx-blackout]');
		expect(blackout).not.toBeNull();
		expect(slideBox.contains(blackout)).toBeFalsy();
	});
});
