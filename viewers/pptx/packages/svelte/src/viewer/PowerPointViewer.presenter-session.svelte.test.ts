import type { PresenterSessionChannel } from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import PowerPointViewer from './PowerPointViewer.svelte';
import { PresenterSession } from './presentation';
import type { PowerPointViewerProps } from './types';

/**
 * Issue #897: the `presenterSession` prop reaches the shared presenter-session controller on
 * both sides, so a viewer in an opaque-origin sandboxed frame can run an audience window over
 * the host's own transport.
 */
async function sampleDeck(): Promise<Uint8Array> {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 2 });
	try {
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}

function hostChannel(): PresenterSessionChannel & { posted: unknown[] } {
	const posted: unknown[] = [];
	return {
		posted,
		postMessage: (message) => void posted.push(message),
		addEventListener: vi.fn(),
		removeEventListener: vi.fn(),
		close: vi.fn(),
	};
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

function mountViewer(props: PowerPointViewerProps): void {
	const target = document.createElement('div');
	document.body.append(target);
	const instance = mount(PowerPointViewer, { target, props });
	cleanups.push(() => void unmount(instance));
	flushSync();
}

describe('presenterSession prop', () => {
	it('audience: loads the deck through loadDeck and listens on the host channel', async () => {
		window.location.hash = '#pptx-audience&nonce=session-1';
		const deck = await sampleDeck();
		const loadDeck = vi.fn(async () => deck);
		const channel = hostChannel();
		const onload = vi.fn();
		mountViewer({ presenterSession: { loadDeck, channel }, onload });
		await vi.waitFor(() => expect(onload).toHaveBeenCalledOnce(), { timeout: 15000 });
		expect(loadDeck).toHaveBeenCalledWith('session-1');
		expect(channel.addEventListener).toHaveBeenCalledWith('message', expect.any(Function));
		expect(channel.posted).toContainEqual(
			expect.objectContaining({ type: 'audience-ready', sessionId: 'session-1' }),
		);
	});

	it('presenter: hands the deck to storeDeck and reports a failed hand-off', async () => {
		const popup = { closed: false, close: vi.fn(), location: { replace: vi.fn() } };
		popup.close.mockImplementation(() => {
			popup.closed = true;
		});
		vi.spyOn(window, 'open').mockReturnValue(popup as unknown as Window);
		const storeDeck = vi.fn(() => Promise.reject(new Error('no storage')));
		const onHandoffError = vi.fn();
		const session = new PresenterSession({
			getSource: () => new Uint8Array([1, 2]),
			onAudienceSlide: () => undefined,
			onAudienceExit: () => undefined,
			getPresenterSession: () => ({ storeDeck, channel: hostChannel() }),
			onHandoffError,
		});
		cleanups.push(() => session.dispose());
		expect(session.openAudience()).toBe(true);
		await vi.waitFor(() => expect(onHandoffError).toHaveBeenCalled());
		expect(storeDeck).toHaveBeenCalledWith(expect.any(String), new Uint8Array([1, 2]), {
			audienceWindow: popup,
		});
		expect(onHandoffError).toHaveBeenCalledWith(expect.objectContaining({ stage: 'store' }));
		expect(popup.close).toHaveBeenCalled();
	});
});
