import { afterEach, describe, expect, it, vi } from 'vitest';

import { createPresenterSessionController } from './presenter-session-controller';
import type { PresenterSessionChannel } from './presenter-session-controller';
import {
	deferredPresenterSessionHostDeps,
	hostAudienceDeckSession,
	loadPresenterSessionDeck,
	PresenterSessionHandoffError,
	presenterSessionHostDeps,
} from './presenter-session-host';
import type { PptxPresenterSessionOptions } from './presenter-session-host';

/**
 * A host transport like the one a sandboxed host builds over `postMessage`: two ends, each
 * delivering what the other posts. Tracks whether anyone closed it.
 */
function hostChannelPair() {
	const ends: { listeners: Set<(event: MessageEvent) => void>; closed: boolean }[] = [];
	const end = (index: 0 | 1): PresenterSessionChannel & { closed: boolean } => {
		const state = { listeners: new Set<(event: MessageEvent) => void>(), closed: false };
		ends[index] = state;
		return {
			get closed() {
				return state.closed;
			},
			postMessage(message) {
				for (const listener of ends[index === 0 ? 1 : 0]!.listeners) {
					listener({ data: structuredClone(message) } as MessageEvent);
				}
			},
			addEventListener: (_type, listener) => state.listeners.add(listener),
			removeEventListener: (_type, listener) => state.listeners.delete(listener),
			close() {
				state.closed = true;
			},
		};
	};
	return [end(0), end(1)] as const;
}

function fakeWindow(hash = '', href = `https://sandbox.example.test/frame${hash}`) {
	const popup = { closed: false, close: vi.fn(), location: { replace: vi.fn() } };
	popup.close.mockImplementation(() => {
		popup.closed = true;
	});
	const win = {
		location: { hash, href },
		open: vi.fn(() => popup),
		addEventListener: vi.fn(),
		removeEventListener: vi.fn(),
	};
	return { win: win as unknown as Window, popup };
}

afterEach(() => {
	vi.restoreAllMocks();
});

describe('presenterSessionHostDeps', () => {
	it('keeps every default when the host passes nothing', () => {
		expect(presenterSessionHostDeps(undefined)).toEqual({});
		expect(presenterSessionHostDeps({})).toEqual({});
	});

	it('round-trips the deck and snapshots over the host transport, with no IndexedDB or BroadcastChannel', async () => {
		vi.stubGlobal('BroadcastChannel', undefined);
		vi.stubGlobal('indexedDB', undefined);
		try {
			const [presenterEnd, audienceEnd] = hostChannelPair();
			const decks = new Map<string, Uint8Array>();
			const presenterOptions: PptxPresenterSessionOptions = {
				audienceUrl: () => 'https://host.example.test/audience',
				storeDeck: (sessionId, bytes) => {
					decks.set(sessionId, new Uint8Array(bytes));
				},
				clearDeck: (sessionId) => {
					decks.delete(sessionId);
				},
				channel: presenterEnd,
			};
			const presenterWin = fakeWindow('', 'about:srcdoc');
			const presenter = createPresenterSessionController({
				window: presenterWin.win,
				getSource: () => new Uint8Array([7, 7]),
				...presenterSessionHostDeps(presenterOptions),
			});
			expect(presenter.openAudience()).toBe(true);
			const { sessionId } = presenter.getSnapshot();
			await vi.waitFor(() => expect(presenterWin.popup.location.replace).toHaveBeenCalled());
			expect(presenterWin.popup.location.replace).toHaveBeenCalledWith(
				`https://host.example.test/audience#pptx-audience&nonce=${sessionId}`,
			);

			// The audience page: its viewer reads the deck and listens on the other end.
			const audienceOptions: PptxPresenterSessionOptions = {
				loadDeck: (id) => decks.get(id)?.buffer as ArrayBuffer,
				channel: audienceEnd,
			};
			await expect(loadPresenterSessionDeck(audienceOptions, sessionId)).resolves.toEqual(
				new Uint8Array([7, 7]),
			);
			const onAudienceSlide = vi.fn();
			const onAudienceExit = vi.fn();
			const audience = createPresenterSessionController({
				window: fakeWindow(`#pptx-audience&nonce=${sessionId}`).win,
				onAudienceSlide,
				onAudienceExit,
				...presenterSessionHostDeps(audienceOptions),
			});
			audience.connect();
			presenter.updateSnapshot({ slideIndex: 3 });
			expect(onAudienceSlide).toHaveBeenLastCalledWith(3);
			presenter.closeAudience();
			expect(onAudienceExit).toHaveBeenCalledTimes(1);
			expect(decks.size).toBe(0);
			// The host owns its channel: disposing a viewer never closes it.
			audience.dispose();
			presenter.dispose();
			expect(presenterEnd.closed).toBe(false);
			expect(audienceEnd.closed).toBe(false);
		} finally {
			vi.unstubAllGlobals();
		}
	});

	it('closes a channel the host opened with createChannel', () => {
		const [end] = hostChannelPair();
		const presenter = createPresenterSessionController({
			window: fakeWindow().win,
			...presenterSessionHostDeps({ createChannel: () => end }),
		});
		presenter.connect();
		presenter.dispose();
		expect(end.closed).toBe(true);
	});
});

describe('handoff failures', () => {
	it('reports a failed default store instead of silently closing the window', async () => {
		vi.stubGlobal('indexedDB', undefined);
		try {
			const { win, popup } = fakeWindow();
			const onHandoffError = vi.fn();
			const onAudienceClosed = vi.fn();
			const presenter = createPresenterSessionController({
				window: win,
				createChannel: () => null,
				getSource: () => new Uint8Array([1]),
				onHandoffError,
				onAudienceClosed,
			});
			expect(presenter.openAudience()).toBe(true);
			await vi.waitFor(() => expect(onHandoffError).toHaveBeenCalledTimes(1));
			const error = onHandoffError.mock.calls[0]![0] as PresenterSessionHandoffError;
			expect(error).toBeInstanceOf(PresenterSessionHandoffError);
			expect(error.stage).toBe('store');
			expect(error.cause).toBeDefined();
			expect(popup.close).toHaveBeenCalled();
			expect(popup.location.replace).not.toHaveBeenCalled();
			expect(onAudienceClosed).toHaveBeenCalledTimes(1);
			expect(presenter.getSnapshot()).toMatchObject({ audienceOpen: false, sessionId: '' });
			presenter.dispose();
		} finally {
			vi.unstubAllGlobals();
		}
	});

	it('writes the failure to the console when no handler is set', async () => {
		const consoleError = vi.spyOn(console, 'error').mockImplementation(() => undefined);
		const { win, popup } = fakeWindow();
		const presenter = createPresenterSessionController({
			window: win,
			createChannel: () => null,
			getSource: () => new Uint8Array([1]),
			storeDeck: () => Promise.reject(new Error('quota')),
		});
		presenter.openAudience();
		await vi.waitFor(() => expect(consoleError).toHaveBeenCalledTimes(1));
		expect(String((consoleError.mock.calls[0]![0] as Error).message)).toContain('quota');
		expect(popup.close).toHaveBeenCalled();
		presenter.dispose();
	});
});

describe('loadPresenterSessionDeck', () => {
	it('returns null when the host has no deck', async () => {
		await expect(loadPresenterSessionDeck({ loadDeck: () => null }, 'id')).resolves.toBeNull();
	});
});

describe('hostAudienceDeckSession', () => {
	const loadDeck = () => null;
	it('names the session only for an audience page with a host loadDeck and no source', () => {
		expect(hostAudienceDeckSession({ loadDeck }, false, '#pptx-audience&nonce=abc')).toBe('abc');
		expect(hostAudienceDeckSession({ loadDeck }, true, '#pptx-audience&nonce=abc')).toBeNull();
		expect(hostAudienceDeckSession({}, false, '#pptx-audience&nonce=abc')).toBeNull();
		expect(hostAudienceDeckSession({ loadDeck }, false, '')).toBeNull();
	});
});

describe('deferredPresenterSessionHostDeps', () => {
	it('reads the option when each hook runs, falling back to the defaults', async () => {
		let options: PptxPresenterSessionOptions | undefined;
		const deps = deferredPresenterSessionHostDeps(() => options);
		expect(deps.audienceUrl('s')).toBeUndefined();
		const storeDeck = vi.fn();
		const [end] = hostChannelPair();
		options = { storeDeck, channel: end, audienceUrl: (id) => `https://host.test/${id}` };
		expect(deps.audienceUrl('s')).toBe('https://host.test/s');
		const popup = {} as Window;
		await deps.storeDeck('s', new Uint8Array([1]), { audienceWindow: popup });
		expect(storeDeck).toHaveBeenCalledWith('s', new Uint8Array([1]), { audienceWindow: popup });
		const channel = deps.createChannel()!;
		channel.close();
		expect(end.closed).toBe(false);
	});
});
