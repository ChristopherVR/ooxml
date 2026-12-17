import { PRESENTATION_MESSAGE_ORIGIN } from 'ooxml-ui/pptx';
import type { PresenterSessionChannel } from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import PowerPointViewer from './PowerPointViewer.svelte';

/**
 * The presenter answers the audience tab's `audience-ready` with its current slide, which can
 * arrive before the tab has parsed its own copy of the deck. The audience used to clamp that
 * index to an empty deck and show slide 1 until the presenter moved on.
 */
async function sampleDeck(): Promise<Uint8Array> {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 3 });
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

describe('audience display first slide', () => {
	it('shows the presenter slide that arrived before the deck had parsed', async () => {
		window.location.hash = '#pptx-audience&nonce=first-1';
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
		let releaseDeck: () => void = () => undefined;
		const deckReady = new Promise<void>((resolve) => {
			releaseDeck = resolve;
		});
		const onload = vi.fn();
		const onslidechange = vi.fn();
		const target = document.createElement('div');
		document.body.append(target);
		const instance = mount(PowerPointViewer, {
			target,
			props: {
				presenterSession: {
					loadDeck: async () => {
						await deckReady;
						return deck;
					},
					channel,
				},
				onload,
				onslidechange,
			},
		});
		cleanups.push(() => void unmount(instance));
		await vi.waitFor(() => expect(listeners.length).toBeGreaterThan(0));

		for (const listener of listeners) {
			listener(
				new MessageEvent('message', {
					data: {
						origin: PRESENTATION_MESSAGE_ORIGIN,
						type: 'presenter-state',
						sessionId: 'first-1',
						snapshot: {
							slideIndex: 2,
							buildStep: 0,
							sequence: 1,
							blackout: 'none',
							paused: false,
							elapsedMs: 0,
						},
					},
				}),
			);
		}
		flushSync();
		releaseDeck();
		await vi.waitFor(() => expect(onload).toHaveBeenCalledOnce(), { timeout: 15000 });
		flushSync();
		await vi.waitFor(() => expect(onslidechange).toHaveBeenLastCalledWith(2));
	});
});
