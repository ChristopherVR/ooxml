import { afterEach, describe, expect, it, vi } from 'vitest';

import { createPptxViewer } from './PptxViewer';
import type { PptxViewerInstance, PptxViewerOptions } from './types';

/**
 * Issue #897: the host's `presenterSession` hand-off reaches the shared presenter-session
 * controller, so a viewer in an opaque-origin sandboxed frame can open the audience window.
 */
let active: PptxViewerInstance[] = [];

async function deck(): Promise<Uint8Array> {
	const { PptxHandler } = await import('pptx-viewer-core');
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 1 });
	const bytes = await handler.save(data.slides);
	handler.dispose();
	return bytes;
}

function fakePopup() {
	const popup = { closed: false, close: vi.fn(), location: { replace: vi.fn() }, moveTo: vi.fn() };
	popup.close.mockImplementation(() => {
		popup.closed = true;
	});
	vi.spyOn(window, 'open').mockReturnValue(popup as unknown as Window);
	return popup;
}

async function mount(options: PptxViewerOptions): Promise<PptxViewerInstance> {
	const container = document.createElement('div');
	document.body.appendChild(container);
	const viewer = createPptxViewer(container, options);
	active.push(viewer);
	await viewer.loadFile(await deck());
	return viewer;
}

afterEach(async () => {
	for (const viewer of active) {
		viewer.destroy();
	}
	active = [];
	document.body.replaceChildren();
	vi.restoreAllMocks();
	await new Promise<void>((resolve) => {
		setTimeout(resolve, 0);
	});
});

// The deck is saved for the audience window, which takes seconds on a busy machine.
const SAVED = { timeout: 15_000 };

describe('PptxViewer presenterSession option', { timeout: 60_000 }, () => {
	it('hands the deck to the host and opens the host audience page', async () => {
		const popup = fakePopup();
		const storeDeck = vi.fn();
		const channel = {
			postMessage: vi.fn(),
			addEventListener: vi.fn(),
			removeEventListener: vi.fn(),
			close: vi.fn(),
		};
		const viewer = await mount({
			presenterSession: {
				audienceUrl: (id) => `https://host.example.test/audience?session=${id}`,
				storeDeck,
				channel,
			},
		});
		(viewer as unknown as { openAudienceWindow(): void }).openAudienceWindow();
		await vi.waitFor(() => expect(popup.location.replace).toHaveBeenCalled(), SAVED);
		const [sessionId, bytes, context] = storeDeck.mock.calls[0]!;
		expect(bytes).toBeInstanceOf(Uint8Array);
		expect(context).toEqual({ audienceWindow: popup });
		expect(String(popup.location.replace.mock.calls[0]![0])).toBe(
			`https://host.example.test/audience?session=${sessionId}#pptx-audience&nonce=${sessionId}`,
		);
		expect(channel.addEventListener).toHaveBeenCalledWith('message', expect.any(Function));
		viewer.destroy();
		// The host owns its channel.
		expect(channel.close).not.toHaveBeenCalled();
	});

	it('reports a failed hand-off through onError', async () => {
		vi.spyOn(console, 'error').mockImplementation(() => undefined);
		const popup = fakePopup();
		const onError = vi.fn();
		const viewer = await mount({
			onError,
			presenterSession: { storeDeck: () => Promise.reject(new Error('no storage')) },
		});
		(viewer as unknown as { openAudienceWindow(): void }).openAudienceWindow();
		await vi.waitFor(() => expect(onError).toHaveBeenCalled(), SAVED);
		expect(onError).toHaveBeenCalledWith(
			'The audience window could not receive the presentation, so it was closed.',
			expect.objectContaining({ name: 'PresenterSessionHandoffError', stage: 'store' }),
		);
		expect(popup.close).toHaveBeenCalled();
	});
});
