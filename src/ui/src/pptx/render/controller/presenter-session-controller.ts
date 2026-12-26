/**
 * The presenter and audience windows of a slide show as a headless controller: opening the
 * audience window, handing it the deck, keeping it in step over the `BroadcastChannel`, the
 * Swap Displays command and ending the session, plus the audience side of the same protocol.
 *
 * A page opened with the `#pptx-audience&nonce=...` hash is the audience; any other page is a
 * presenter. The controller owns the {@link PresentationSnapshot} both sides share: a presenter
 * publishes it on every change while an audience window is open, an audience adopts each one it
 * receives.
 *
 * One behaviour where the bindings had drifted:
 *
 *  - the popup opens synchronously inside the user gesture, then the deck is stored and the
 *    popup navigated; with no deck to hand over it is navigated anyway (the host may load its
 *    own source there), and a failed hand-over closes it and is reported through
 *    `onHandoffError` (a {@link PresenterSessionHandoffError}), never silently;
 *  - "audience ready" is answered with the current snapshot, never one captured at open;
 *  - a popup the user closes is noticed within a second and the session ended;
 *  - the console's timer lives here, so Pause and Reset (`updateSnapshot` with `paused` or
 *    `elapsedMs`) stop and restart the elapsed time itself, and it survives closing the console
 *    or swapping it for the phone layout; a host calls `startTimer` when a show begins;
 *  - the stored deck is cleared on close, on page unload and when the audience receives the
 *    exit message.
 *
 * @module render/controller/presenter-session-controller
 */

import {
	createPresenterTimer,
	mergePresentationSnapshot,
	patchPresenterTimer,
} from '../presenter-console';
import type { PresenterTimerState } from '../presenter-console';
import {
	buildPresentationAudienceUrl,
	clearPresentationDeck,
	createInitialPresentationSnapshot,
	createPresentationSessionId,
	isPresentationSessionMessage,
	parsePresentationSessionId,
	placeAudienceWindow,
	PRESENTATION_MESSAGE_ORIGIN,
	resolveAudienceScreenPlacement,
	storePresentationDeck,
	swapPresentationWindows,
} from '../presentation-session';
import type { PresentationSnapshot } from '../presentation-session-types';
import { audienceBounceSettled } from '../presenter-show-lifecycle';
import { createControllerStore } from './controller';
import type { PptxController } from './controller';
import { createPresenterDeckRefresh, type DeckSlideIds } from './presenter-deck-refresh';
import {
	audienceRoute,
	createDefaultPresenterChannel,
	PresenterSessionHandoffError,
} from './presenter-session-host';
import type {
	PresenterSessionDeckContext,
	PresenterSessionHandoffStage,
} from './presenter-session-host';

export type PresenterSessionRole = 'presenter' | 'audience';

export interface PresenterSessionState {
	readonly role: PresenterSessionRole;
	/** A presenter's audience window is open. Always false for an audience. */
	readonly audienceOpen: boolean;
	/** The open session's id, or '' when none. */
	readonly sessionId: string;
	/** The state both windows share. */
	readonly snapshot: PresentationSnapshot;
	/** The console's elapsed-time timer; read it with `presenterElapsed(timer, now)`. */
	readonly timer: PresenterTimerState;
}

/** The part of `BroadcastChannel` the controller uses. */
export interface PresenterSessionChannel {
	postMessage(message: unknown): void;
	addEventListener(type: 'message', listener: (event: MessageEvent) => void): void;
	removeEventListener(type: 'message', listener: (event: MessageEvent) => void): void;
	close(): void;
}

type DeckBytes = ArrayBuffer | Uint8Array;

/** Puts a deck that is ready on screen. */
export interface PreparedAudienceDeck {
	(): void;
	/** It is not shown after all: lets go of what it holds. */
	discard?(): void;
}

export interface PresenterSessionControllerDeps {
	/** The page's window; defaults to the global `window` (none during SSR). */
	window?: Window | null;
	/**
	 * The deck to hand the audience window when `getCurrentDeck` gives none, or null when there is
	 * none either. May be async.
	 */
	getSource?(): DeckBytes | null | undefined | Promise<DeckBytes | null | undefined>;
	/**
	 * The deck as it is on screen now, written as File > Save would: what the audience window is
	 * opened with, and what {@link PresenterSessionController.deckChanged} hands over. `getSource` may
	 * give the file as it was opened, so without this an open audience window keeps its deck.
	 */
	getCurrentDeck?(): DeckBytes | null | undefined | Promise<DeckBytes | null | undefined>;
	/** Audience: the presenter's snapshot arrived (after the state was adopted). */
	onAudienceSnapshot?(snapshot: PresentationSnapshot): void;
	/** Audience: the presenter moved to a slide (a snapshot or a bare slide change). */
	onAudienceSlide?(slideIndex: number): void;
	/** Audience: the presenter ended the session. The host decides what that looks like. */
	onAudienceExit?(): void;
	/**
	 * Audience: the presenter stored a changed deck. Read it (`loadPresenterSessionDeck`) and get it
	 * ready while the slide on screen stays; the function it resolves with puts it on screen, and
	 * runs right before the snapshot that counts in it. An audience without this keeps the deck it
	 * was opened with, and the presenter goes on naming its slides.
	 */
	prepareAudienceDeck?(sessionId: string): Promise<PreparedAudienceDeck>;
	/** Presenter: a changed deck could not be stored. The audience keeps the one it has. */
	onDeckRefreshError?(error: unknown): void;
	/** Presenter: the audience window was closed, by the user or by {@link PresenterSessionController.closeAudience}. */
	onAudienceClosed?(): void;
	/** The first snapshot's slide; defaults to 0. */
	initialSlideIndex?: number;
	/**
	 * An HTTP(S) route owned by the host. The controller appends the audience session fragment;
	 * undefined keeps this page's address.
	 */
	audienceUrl?(sessionId: string): string | URL | undefined;
	/** The snapshot transport; defaults to a `BroadcastChannel`. */
	createChannel?(): PresenterSessionChannel | null;
	/** Hand the deck to the audience session; defaults to the same-origin IndexedDB store. */
	storeDeck?(
		sessionId: string,
		bytes: DeckBytes,
		context: PresenterSessionDeckContext,
	): Promise<void> | void;
	/** Drop a stored deck; defaults to the same-origin IndexedDB store. */
	clearDeck?(sessionId: string): Promise<void> | void;
	/**
	 * Presenter: the deck could not be handed to the audience window, which was closed. Without
	 * this hook the error is written to the console.
	 */
	onHandoffError?(error: PresenterSessionHandoffError): void;
	/** How often a presenter checks that the popup is still open; defaults to 1000 ms. */
	pollMs?: number;
}

export interface PresenterSessionController extends PptxController<PresenterSessionState> {
	/** Start listening (idempotent); an audience announces itself to its presenter. */
	connect(): void;
	/** Presenter: open the audience window. False when the popup was blocked. */
	openAudience(): boolean;
	/** Presenter: tell the audience the session ended and close its window. */
	closeAudience(): void;
	/** A show begins: the elapsed time restarts from zero, running. */
	startTimer(): void;
	/** Merge `patch` into the shared snapshot and publish it; `paused` and `elapsedMs` drive the timer. */
	updateSnapshot(patch: Partial<PresentationSnapshot>): void;
	/** Replace the shared snapshot (a binding that owns the snapshot elsewhere) and publish it. */
	setSnapshot(snapshot: PresentationSnapshot): void;
	/**
	 * Presenter: the deck changed while the show runs. Hands it to an open audience window, which
	 * stays on its slide. Call it with the slides from before and after the change, in the same task
	 * and before the snapshot gets another slide index. Several calls in a row are one hand-over.
	 */
	deckChanged(before: DeckSlideIds, now: DeckSlideIds): void;
	/** Presenter: PowerPoint's Swap Displays. False when no audience window or no Window Management API. */
	swapDisplays(): Promise<boolean>;
	/** The open audience window, for hosts that position or focus it. */
	audienceWindow(): Window | null;
	/** Close the audience window (presenter) and the channel. */
	dispose(): void;
}

function hostWindow(deps: PresenterSessionControllerDeps): Window | null {
	if (deps.window !== undefined) {
		return deps.window;
	}
	return typeof window === 'undefined' ? null : window;
}

/** Create the presenter-session controller for this page. */
export function createPresenterSessionController(
	deps: PresenterSessionControllerDeps = {},
): PresenterSessionController {
	const win = hostWindow(deps);
	const audienceSessionId = win ? parsePresentationSessionId(win.location.hash) : null;
	const role: PresenterSessionRole = audienceSessionId === null ? 'presenter' : 'audience';
	const storeDeck = deps.storeDeck ?? storePresentationDeck;
	const clearDeck = deps.clearDeck ?? clearPresentationDeck;
	const pollMs = deps.pollMs ?? 1000;
	const clearSessionDeck = (sessionId: string): void => {
		try {
			void Promise.resolve(clearDeck(sessionId)).catch(() => undefined);
		} catch {
			// Host cleanup is best-effort and must not prevent closing the window.
		}
	};
	const store = createControllerStore<PresenterSessionState>({
		role,
		audienceOpen: false,
		sessionId: audienceSessionId ?? '',
		snapshot: createInitialPresentationSnapshot(deps.initialSlideIndex ?? 0),
		timer: createPresenterTimer(),
	});

	let channel: PresenterSessionChannel | null | undefined;
	let popup: Window | null = null;
	let poll: ReturnType<typeof setInterval> | null = null;
	let connected = false;

	const getChannel = (): PresenterSessionChannel | null => {
		if (channel === undefined) {
			channel = (deps.createChannel ?? createDefaultPresenterChannel)();
		}
		return channel;
	};
	const post = (message: Record<string, unknown>): void => {
		try {
			getChannel()?.postMessage({ origin: PRESENTATION_MESSAGE_ORIGIN, ...message });
		} catch {
			// A closed channel: nothing to tell.
		}
	};
	const publish = (): void => {
		const { role: current, sessionId, snapshot } = store.getSnapshot();
		if (current === 'presenter' && sessionId) {
			post({ type: 'presenter-state', sessionId, snapshot: refresh.toAudience(snapshot) });
		}
	};
	const refresh = createPresenterDeckRefresh({
		async store(revision) {
			const bytes = await deps.getCurrentDeck?.();
			const { sessionId } = store.getSnapshot();
			const target = popup;
			if (!bytes || !sessionId || !target) return false;
			await storeDeck(sessionId, bytes, { audienceWindow: target, revision });
			// Ended meanwhile: nobody else clears it.
			if (store.getSnapshot().sessionId !== sessionId) clearSessionDeck(sessionId);
			return true;
		},
		announce(revision) {
			post({ type: 'presenter-deck', sessionId: store.getSnapshot().sessionId, revision });
		},
		publish,
		failed: (error) => deps.onDeckRefreshError?.(error),
	});
	/** Audience: the changed deck that is ready, until the presenter counts in it. */
	let prepared: { revision: number; show: PreparedAudienceDeck | undefined } | undefined;
	const dropPrepared = (): void => {
		prepared?.show?.discard?.();
		prepared = undefined;
	};
	const prepareDeck = async (sessionId: string, revision: number): Promise<void> => {
		if (!deps.prepareAudienceDeck) return;
		const own: NonNullable<typeof prepared> = { revision, show: undefined };
		dropPrepared();
		prepared = own;
		try {
			own.show = await deps.prepareAudienceDeck(sessionId);
		} catch {
			// It keeps the deck it has: the presenter is not told that this one is there.
			return;
		}
		if (prepared === own) post({ type: 'audience-deck-ready', sessionId, revision });
		// A newer one was announced meanwhile, or the window goes away.
		else own.show.discard?.();
	};
	const showPrepared = (revision: number | undefined): void => {
		if (!prepared?.show || prepared.revision !== revision) return;
		const { show } = prepared;
		prepared = undefined;
		show();
	};
	const stopPoll = (): void => {
		if (poll !== null) {
			clearInterval(poll);
			poll = null;
		}
	};
	const endSession = (closeWindow: boolean): void => {
		const { sessionId, audienceOpen } = store.getSnapshot();
		if (role !== 'presenter' || (!sessionId && !popup)) {
			return;
		}
		if (sessionId) {
			post({ type: 'presenter-exit', sessionId });
			clearSessionDeck(sessionId);
		}
		if (closeWindow) {
			try {
				popup?.close();
			} catch {
				// A window we can no longer reach.
			}
		}
		popup = null;
		refresh.stop();
		stopPoll();
		store.update((state) => ({ ...state, audienceOpen: false, sessionId: '' }));
		if (audienceOpen) {
			deps.onAudienceClosed?.();
		}
	};

	const onMessage = (event: MessageEvent): void => {
		const message: unknown = event.data;
		if (!isPresentationSessionMessage(message)) {
			return;
		}
		const state = store.getSnapshot();
		if (role === 'audience') {
			if (message.sessionId !== audienceSessionId) {
				return;
			}
			if (message.type === 'presenter-deck') {
				void prepareDeck(message.sessionId, message.revision);
			} else if (message.type === 'presenter-state') {
				showPrepared(message.snapshot.deckRevision);
				store.set({ ...state, snapshot: message.snapshot });
				deps.onAudienceSnapshot?.(message.snapshot);
				deps.onAudienceSlide?.(message.snapshot.slideIndex);
			} else if (message.type === 'presenter-slide-change') {
				deps.onAudienceSlide?.(message.slideIndex);
			} else if (message.type === 'presenter-exit') {
				clearSessionDeck(message.sessionId);
				deps.onAudienceExit?.();
			}
		} else if (message.type === 'audience-ready' && message.sessionId === state.sessionId) {
			refresh.audienceLoaded();
			publish();
		} else if (message.type === 'audience-deck-ready' && message.sessionId === state.sessionId) {
			refresh.audienceReady(message.revision);
		}
	};
	const onUnload = (): void => {
		const { sessionId } = store.getSnapshot();
		if (sessionId && role === 'presenter') {
			clearSessionDeck(sessionId);
		}
	};

	const connect = (): void => {
		if (connected) {
			return;
		}
		connected = true;
		getChannel()?.addEventListener('message', onMessage);
		if (role === 'audience' && audienceSessionId) {
			post({ type: 'audience-ready', sessionId: audienceSessionId });
		} else {
			win?.addEventListener('beforeunload', onUnload);
		}
	};

	const updateSnapshot = (patch: Partial<PresentationSnapshot>): void => {
		const state = store.getSnapshot();
		const timer = patchPresenterTimer(state.timer, patch);
		const snapshot = mergePresentationSnapshot(
			state.snapshot,
			timer === state.timer ? patch : { ...patch, elapsedMs: timer.elapsedMs },
		);
		if (snapshot === state.snapshot && timer === state.timer) {
			return;
		}
		store.set({ ...state, snapshot, timer });
		if (snapshot !== state.snapshot) {
			publish();
		}
	};

	return {
		getSnapshot: store.getSnapshot,
		subscribe: store.subscribe,
		connect,
		openAudience() {
			if (role !== 'presenter' || !win) {
				return false;
			}
			endSession(true);
			connect();
			// Opened synchronously inside the user gesture so a popup blocker lets it through;
			// the deck is stored while the blank window waits.
			const opened = win.open(
				'about:blank',
				'pptx-viewer-audience',
				'popup=yes,width=1280,height=720',
			);
			if (!opened) {
				return false;
			}
			popup = opened;
			const sessionId = createPresentationSessionId();
			store.update((state) => ({ ...state, audienceOpen: true, sessionId }));
			void resolveAudienceScreenPlacement(win).then((placement) => {
				if (placement && popup === opened && !opened.closed) {
					placeAudienceWindow(opened, placement);
				}
				return undefined;
			});
			const current = (): boolean =>
				popup === opened && !opened.closed && store.getSnapshot().sessionId === sessionId;
			const stage = <T>(
				name: PresenterSessionHandoffStage,
				run: () => T | Promise<T>,
			): Promise<T> =>
				Promise.resolve()
					.then(run)
					.catch((cause: unknown) => {
						throw cause instanceof PresenterSessionHandoffError
							? cause
							: new PresenterSessionHandoffError(name, cause);
					});
			const handoff = Promise.resolve()
				.then(async () => {
					if (!current()) return;
					const url = await stage('route', () =>
						audienceRoute(win.location.href, deps.audienceUrl?.(sessionId)),
					);
					if (deps.getCurrentDeck) await audienceBounceSettled(win.document);
					const bytes = await stage('source', async () => {
						try {
							const deck = await deps.getCurrentDeck?.();
							if (deck) return deck;
						} catch {
							// The deck as it was opened is better than no audience window.
						}
						return deps.getSource?.();
					});
					if (bytes && current()) {
						await stage('store', () => storeDeck(sessionId, bytes, { audienceWindow: opened }));
						if (!current()) clearSessionDeck(sessionId);
					}
					if (current()) opened.location.replace(buildPresentationAudienceUrl(url, sessionId));
				})
				.catch((error: unknown) => {
					if (!current()) {
						clearSessionDeck(sessionId);
						return;
					}
					endSession(true);
					const failure =
						error instanceof PresenterSessionHandoffError
							? error
							: new PresenterSessionHandoffError('store', error);
					if (deps.onHandoffError) deps.onHandoffError(failure);
					else console.error(failure);
				});
			refresh.start(handoff);
			poll = setInterval(() => {
				if (popup === opened && opened.closed) {
					endSession(false);
				}
			}, pollMs);
			return true;
		},
		closeAudience: () => endSession(true),
		startTimer: () => updateSnapshot({ paused: false, elapsedMs: 0 }),
		updateSnapshot,
		setSnapshot(snapshot) {
			const state = store.getSnapshot();
			if (snapshot !== state.snapshot) {
				store.set({ ...state, snapshot });
				publish();
			}
		},
		deckChanged: refresh.changed,
		async swapDisplays() {
			const target = popup;
			if (!win || !target || target.closed) {
				return false;
			}
			return swapPresentationWindows(win, target);
		},
		audienceWindow: () => (popup && !popup.closed ? popup : null),
		dispose() {
			endSession(true);
			dropPrepared();
			win?.removeEventListener('beforeunload', onUnload);
			if (channel) {
				channel.removeEventListener('message', onMessage);
				try {
					channel.close();
				} catch {
					// Already closed.
				}
			}
			channel = undefined;
			connected = false;
		},
	};
}
