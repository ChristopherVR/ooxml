/**
 * Demo-only host hand-off for the audience window (issue #897), shared by all five demos so the
 * framework-neutral e2e spec (`e2e/pptx/presenter-session-host.spec.ts`) drives every binding the
 * same way. `?hostAudience=1` passes the viewer a `presenterSession` that carries the deck and the
 * slide-show snapshots over `postMessage` between the presenter's page and the audience window it
 * opened, as a host with the viewer in an opaque-origin sandboxed frame would (no IndexedDB, no
 * BroadcastChannel). The audience window opens this same demo page with the same flag.
 *
 * Both windows are this site's own page, so every message names this page's origin as its target
 * and is accepted only from the expected window at that origin: the deck and speaker notes never go
 * to whatever document the other window holds by then. A host whose frame really is opaque cannot
 * name an origin that way and must not fall back to `'*'`; it sets up a verified channel instead
 * (see "Sandboxed frames and the audience window" in `docs/pptx/guide/runtime-environments.md`).
 *
 * Without the flag nothing is returned and the viewers keep their defaults. Structurally the
 * bindings' `PptxPresenterSessionOptions`; the page's audience branch reads its deck through
 * {@link loadDemoAudienceDeck}.
 */

/** Structurally the viewers' `PresenterSessionChannel` (kept import-free, like the other demo options). */
interface PresenterSessionChannel {
	postMessage(message: unknown): void;
	addEventListener(type: 'message', listener: (event: MessageEvent) => void): void;
	removeEventListener(type: 'message', listener: (event: MessageEvent) => void): void;
	close(): void;
}

/** Structurally the viewers' `DemoPresenterSessionOptions`. */
export interface DemoPresenterSessionOptions {
	audienceUrl?(sessionId: string): string;
	storeDeck?(
		sessionId: string,
		bytes: ArrayBuffer | Uint8Array,
		context: { readonly audienceWindow: Window },
	): void;
	loadDeck?(sessionId: string): Promise<Uint8Array | null>;
	clearDeck?(sessionId: string): void;
	channel?: PresenterSessionChannel;
}

const TAG = 'pptx-demo:host-audience';

/** Whether the page was opened with `?hostAudience=1`. */
export function hostAudienceRequested(): boolean {
	return (
		typeof window !== 'undefined' &&
		new URLSearchParams(window.location.search).get('hostAudience') === '1'
	);
}

interface DemoMessage {
	tag: typeof TAG;
	kind: 'snapshot' | 'need-deck' | 'deck';
	sessionId?: string;
	message?: unknown;
	bytes?: Uint8Array | null;
}

function isDemoMessage(data: unknown): data is DemoMessage {
	return typeof data === 'object' && data !== null && (data as { tag?: unknown }).tag === TAG;
}

/** The origin of both windows: the audience window opens this page's own address. */
const ownOrigin = (): string => window.location.origin;

/** Whether a message's `source` window and `origin` are `peer` at this page's origin. */
const fromPeer = (
	source: MessageEventSource | null,
	origin: string,
	peer: Window | null,
): boolean => peer !== null && source === peer && origin === ownOrigin();

/** A snapshot transport over `postMessage` to the window `peer()` returns. */
function windowChannel(peer: () => Window | null): PresenterSessionChannel {
	const wrapped = new Map<(event: MessageEvent) => void, (event: MessageEvent) => void>();
	return {
		postMessage: (message) =>
			peer()?.postMessage(
				{ tag: TAG, kind: 'snapshot', message } satisfies DemoMessage,
				ownOrigin(),
			),
		addEventListener: (_type, listener) => {
			const onMessage = (event: MessageEvent): void => {
				const data: unknown = event.data;
				if (
					fromPeer(event.source, event.origin, peer()) &&
					isDemoMessage(data) &&
					data.kind === 'snapshot'
				) {
					listener(new MessageEvent('message', { data: data.message }));
				}
			};
			wrapped.set(listener, onMessage);
			window.addEventListener('message', onMessage);
		},
		removeEventListener: (_type, listener) => {
			const onMessage = wrapped.get(listener);
			if (onMessage) {
				window.removeEventListener('message', onMessage);
			}
			wrapped.delete(listener);
		},
		close: () => undefined,
	};
}

let presenterSide: DemoPresenterSessionOptions | undefined;

function createPresenterSide(): DemoPresenterSessionOptions {
	let audience: Window | null = null;
	const decks = new Map<string, Uint8Array>();
	window.addEventListener('message', (event) => {
		const data: unknown = event.data;
		if (
			!fromPeer(event.source, event.origin, audience) ||
			!isDemoMessage(data) ||
			data.kind !== 'need-deck'
		) {
			return;
		}
		const reply: DemoMessage = {
			tag: TAG,
			kind: 'deck',
			sessionId: data.sessionId ?? '',
			bytes: decks.get(data.sessionId ?? '') ?? null,
		};
		audience?.postMessage(reply, ownOrigin());
	});
	return {
		audienceUrl: () => `${window.location.origin}${window.location.pathname}?hostAudience=1`,
		storeDeck: (sessionId, bytes, { audienceWindow }) => {
			audience = audienceWindow;
			decks.set(sessionId, new Uint8Array(bytes));
		},
		clearDeck: (sessionId) => {
			decks.delete(sessionId);
		},
		channel: windowChannel(() => audience),
	};
}

function createAudienceSide(): DemoPresenterSessionOptions {
	const presenter = (): Window | null => window.opener as Window | null;
	return {
		loadDeck: (sessionId) =>
			new Promise<Uint8Array | null>((resolve) => {
				const onMessage = (event: MessageEvent): void => {
					const data: unknown = event.data;
					if (
						!fromPeer(event.source, event.origin, presenter()) ||
						!isDemoMessage(data) ||
						data.kind !== 'deck' ||
						data.sessionId !== sessionId
					) {
						return;
					}
					window.removeEventListener('message', onMessage);
					resolve(data.bytes ?? null);
				};
				window.addEventListener('message', onMessage);
				presenter()?.postMessage(
					{ tag: TAG, kind: 'need-deck', sessionId } satisfies DemoMessage,
					ownOrigin(),
				);
			}),
		channel: windowChannel(presenter),
	};
}

let audienceSide: DemoPresenterSessionOptions | undefined;

/**
 * The page's `presenterSession` option: the audience side on an audience window opened with the
 * flag, the presenter side on any other page with it, undefined without it. One object per page.
 */
export function demoPresenterSession(): DemoPresenterSessionOptions | undefined {
	if (!hostAudienceRequested()) {
		return undefined;
	}
	if (window.location.hash.startsWith('#pptx-audience') && window.opener) {
		audienceSide ??= createAudienceSide();
		return audienceSide;
	}
	presenterSide ??= createPresenterSide();
	return presenterSide;
}

/**
 * The audience window's deck: through the host hand-off with the flag, else through the demo's
 * own `fallback` (the viewer's IndexedDB reader).
 */
export function loadDemoAudienceDeck(
	sessionId: string,
	fallback: (sessionId: string) => Promise<Uint8Array | null>,
): Promise<Uint8Array | null> {
	const loadDeck = demoPresenterSession()?.loadDeck;
	return loadDeck ? loadDeck(sessionId) : fallback(sessionId);
}
