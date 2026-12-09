import type { PptxPresenterSessionOptions, PresenterSessionChannel } from 'ooxml-ui/pptx';
// @vitest-environment happy-dom
/**
 * Issue #897: the `presenterSession` prop reaches the shared presenter-session controller on
 * both sides, so a viewer in an opaque-origin sandboxed frame can run an audience window over
 * the host's own transport.
 */
import { translationsEn } from 'ooxml-ui/pptx/i18n';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

// oxlint-disable-next-line prefer-ending-with-an-expect
vi.mock<typeof import('react-i18next')>(import('react-i18next'), () => ({
	useTranslation: () => ({
		t: (key: string) => translationsEn[key] ?? key,
		i18n: {
			language: 'en',
			languages: ['en'],
			options: { resources: { en: {} } },
			changeLanguage: () => Promise.resolve(),
		},
	}),
}));

const { PptxHandler } = await import('pptx-viewer-core');
const { PowerPointViewer } = await import('../../../index');
const { usePresenterWindow } = await import('./usePresenterWindow');
const { createInitialPresentationSnapshot } = await import('ooxml-ui/pptx');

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

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => {
		root.unmount();
	});
	container.remove();
	window.location.hash = '';
	vi.restoreAllMocks();
	globalThis.IS_REACT_ACT_ENVIRONMENT = false;
});

async function settle(done: () => boolean): Promise<void> {
	for (let attempt = 0; attempt < 100 && !done(); attempt += 1) {
		await act(async () => {
			await new Promise((resolve) => {
				setTimeout(resolve, 20);
			});
		});
	}
}

describe('presenterSession prop', () => {
	it('audience: loads the deck through loadDeck and listens on the host channel', async () => {
		window.location.hash = '#pptx-audience&nonce=session-1';
		const deck = await sampleDeck();
		const loadDeck = vi.fn(async () => deck);
		const channel = hostChannel();
		const onLoad = vi.fn();
		await act(async () => {
			root.render(<PowerPointViewer presenterSession={{ loadDeck, channel }} onLoad={onLoad} />);
		});
		await settle(() => onLoad.mock.calls.length > 0);
		expect(loadDeck).toHaveBeenCalledWith('session-1');
		expect(onLoad).toHaveBeenCalledTimes(1);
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
		const options: PptxPresenterSessionOptions = { storeDeck, channel: hostChannel() };
		const snapshot = createInitialPresentationSnapshot(0);
		const content = new Uint8Array([1, 2]);
		let open: () => boolean = () => false;
		function Probe(): null {
			open = usePresenterWindow({
				currentSlideIndex: 0,
				isPresenterMode: true,
				content,
				snapshot,
				presenterSession: options,
				onHandoffError,
			}).openAudienceWindow;
			return null;
		}
		await act(async () => {
			root.render(<Probe />);
		});
		expect(open()).toBe(true);
		await settle(() => onHandoffError.mock.calls.length > 0);
		expect(storeDeck).toHaveBeenCalledWith(expect.any(String), new Uint8Array([1, 2]), {
			audienceWindow: popup,
		});
		expect(onHandoffError).toHaveBeenCalledWith(expect.objectContaining({ stage: 'store' }));
		expect(popup.close).toHaveBeenCalled();
	});
});
