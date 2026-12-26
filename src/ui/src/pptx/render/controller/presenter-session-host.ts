/**
 * Host-managed hand-off for the presenter and audience windows (issue #897).
 *
 * By default the presenter stores the deck in the page's IndexedDB, keeps the audience window in
 * step over a `BroadcastChannel` and opens the audience on its own address. A viewer in an
 * opaque-origin frame (`<iframe sandbox="allow-scripts allow-popups">` without
 * `allow-same-origin`) has neither, so the host supplies them: `storeDeck` and `loadDeck` carry
 * the bytes, `channel` (or `createChannel`) carries the snapshots and `audienceUrl` names the
 * page the audience window opens. Every binding takes the same {@link PptxPresenterSessionOptions}
 * and maps it onto the shared controller with {@link presenterSessionHostDeps}; the audience
 * side reads the deck with {@link loadPresenterSessionDeck}.
 *
 * @module render/controller/presenter-session-host
 */

import {
	clearPresentationDeck,
	loadPresentationDeck,
	parsePresentationSessionId,
	PRESENTATION_CHANNEL_NAME,
	storePresentationDeck,
} from '../presentation-session';
import type {
	PresenterSessionChannel,
	PresenterSessionControllerDeps,
} from './presenter-session-controller';

type DeckBytes = ArrayBuffer | Uint8Array;

/** What a host's `storeDeck` hook is told besides the session and the bytes. */
export interface PresenterSessionDeckContext {
	/**
	 * The audience window `window.open()` returned, still blank: the deck is stored before it
	 * navigates, so a message posted to it now is lost. Answer the audience page's request
	 * once it has loaded instead (its `event.source`, or keep this reference).
	 */
	readonly audienceWindow: Window;
	/**
	 * Set when the deck changed while the show runs: the same session gets it again, and from now on
	 * `loadDeck` must give this one. It counts up from 1.
	 */
	readonly revision?: number;
}

/** Why the audience window could not be given the deck. */
export type PresenterSessionHandoffStage = 'route' | 'source' | 'store';

/**
 * The audience window could not be opened with the deck: the route was refused (`route`), the
 * deck could not be serialised (`source`) or stored (`store`; for example an opaque-origin
 * sandboxed frame, which has no IndexedDB, with no host `storeDeck` hook). `cause` is the
 * original error.
 */
export class PresenterSessionHandoffError extends Error {
	readonly stage: PresenterSessionHandoffStage;

	constructor(stage: PresenterSessionHandoffStage, cause: unknown) {
		const detail = cause instanceof Error ? cause.message : String(cause);
		super(`The audience window could not be given the presentation (${stage}): ${detail}`, {
			cause,
		});
		this.name = 'PresenterSessionHandoffError';
		this.stage = stage;
	}
}

/**
 * The host's own transport for the presenter and audience windows. Pass the same option to the
 * presenter's viewer and to the audience page's viewer. Any hook left out keeps its default:
 * IndexedDB for the deck, `BroadcastChannel` for the snapshots, this page's address for the
 * audience window.
 */
export interface PptxPresenterSessionOptions {
	/**
	 * Presenter: the HTTP(S) page the audience window opens, instead of this page's address.
	 * The viewer appends its `#pptx-audience&nonce=<sessionId>` fragment.
	 */
	audienceUrl?(sessionId: string): string | URL;
	/**
	 * Presenter: hand the deck to the audience session, instead of the IndexedDB store. Called again
	 * with a `context.revision` when the deck changes during the show.
	 */
	storeDeck?(
		sessionId: string,
		bytes: DeckBytes,
		context: PresenterSessionDeckContext,
	): Promise<void> | void;
	/** Audience: read the deck the presenter handed over, when the viewer was given no source. */
	loadDeck?(
		sessionId: string,
	): Promise<DeckBytes | null | undefined> | DeckBytes | null | undefined;
	/** Drop the host's copy of the deck when the session ends. Make it idempotent. */
	clearDeck?(sessionId: string): Promise<void> | void;
	/**
	 * The snapshot transport, instead of a `BroadcastChannel`. The host owns it: the viewer
	 * subscribes and unsubscribes but never closes it.
	 */
	channel?: PresenterSessionChannel;
	/** Open a snapshot transport per session, which the viewer closes. `channel` wins when both are set. */
	createChannel?(): PresenterSessionChannel | null;
}

/** The default snapshot transport: a `BroadcastChannel`, or null where there is none. */
export function createDefaultPresenterChannel(): PresenterSessionChannel | null {
	try {
		return typeof BroadcastChannel === 'undefined'
			? null
			: new BroadcastChannel(PRESENTATION_CHANNEL_NAME);
	} catch {
		return null;
	}
}

/** A host-owned channel the controller may "close" without closing it for the host. */
function borrowedChannel(channel: PresenterSessionChannel): PresenterSessionChannel {
	return {
		postMessage: (message) => channel.postMessage(message),
		addEventListener: (type, listener) => channel.addEventListener(type, listener),
		removeEventListener: (type, listener) => channel.removeEventListener(type, listener),
		close: () => undefined,
	};
}

/**
 * The controller deps for a binding's `presenterSession` option: the hooks the host set, and
 * nothing for the ones it left out, so the defaults stay in force.
 */
export function presenterSessionHostDeps(
	options: PptxPresenterSessionOptions | null | undefined,
): Pick<
	PresenterSessionControllerDeps,
	'audienceUrl' | 'createChannel' | 'storeDeck' | 'clearDeck'
> {
	if (!options) {
		return {};
	}
	const deps: Pick<
		PresenterSessionControllerDeps,
		'audienceUrl' | 'createChannel' | 'storeDeck' | 'clearDeck'
	> = {};
	if (options.audienceUrl) deps.audienceUrl = (id) => options.audienceUrl!(id);
	if (options.storeDeck)
		deps.storeDeck = (id, bytes, context) => options.storeDeck!(id, bytes, context);
	if (options.clearDeck) deps.clearDeck = (id) => options.clearDeck!(id);
	const { channel } = options;
	if (channel) deps.createChannel = () => borrowedChannel(channel);
	else if (options.createChannel) deps.createChannel = () => options.createChannel!();
	return deps;
}

/**
 * Like {@link presenterSessionHostDeps}, for a binding that only knows the option after the
 * controller exists (an Angular service created before its component's inputs are set): each
 * hook reads the option when it runs and falls back to the default when the host left it out.
 */
export function deferredPresenterSessionHostDeps(
	read: () => PptxPresenterSessionOptions | null | undefined,
): Required<
	Pick<PresenterSessionControllerDeps, 'audienceUrl' | 'createChannel' | 'storeDeck' | 'clearDeck'>
> {
	return {
		audienceUrl: (sessionId) => read()?.audienceUrl?.(sessionId),
		storeDeck: (sessionId, bytes, context) =>
			(read()?.storeDeck ?? storePresentationDeck)(sessionId, bytes, context),
		clearDeck: (sessionId) => (read()?.clearDeck ?? clearPresentationDeck)(sessionId),
		createChannel: () =>
			presenterSessionHostDeps(read()).createChannel?.() ?? createDefaultPresenterChannel(),
	};
}

type SessionDecks = Pick<PresenterSessionControllerDeps, 'getCurrentDeck' | 'prepareAudienceDeck'>;

/**
 * The decks of the open presentation (`sessionDecks` of its live changes) for a controller that is
 * created before them: each hook looks for them when it runs.
 */
export function deferredSessionDecks(read: () => SessionDecks | undefined): Required<SessionDecks> {
	return {
		getCurrentDeck: async () => read()?.getCurrentDeck?.(),
		async prepareAudienceDeck(sessionId) {
			const show = await read()?.prepareAudienceDeck?.(sessionId);
			if (!show) throw new Error('No presentation is open');
			return show;
		},
	};
}

/**
 * Audience: the deck the presenter handed to `sessionId`, through the host's `loadDeck` or the
 * IndexedDB default. Null when there is none.
 */
export async function loadPresenterSessionDeck(
	options: PptxPresenterSessionOptions | null | undefined,
	sessionId: string,
): Promise<Uint8Array | null> {
	const bytes = await (options?.loadDeck ?? loadPresentationDeck)(sessionId);
	if (!bytes) {
		return null;
	}
	return bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
}

/**
 * The audience session a framework binding should load through the host's `loadDeck`, or null.
 * Only when this page is an audience window (`hash`), the host set `loadDeck` and gave the viewer
 * no deck of its own: without the hook the host keeps loading the audience deck itself, as before
 * (`loadAudienceContent`), and a deck the host passes always wins.
 */
export function hostAudienceDeckSession(
	options: PptxPresenterSessionOptions | null | undefined,
	hasSource: boolean,
	hash: string = typeof window === 'undefined' ? '' : window.location.hash,
): string | null {
	if (hasSource || !options?.loadDeck) {
		return null;
	}
	return parsePresentationSessionId(hash);
}

/** The page the audience window opens: the host's HTTP(S) route, or this page. */
export function audienceRoute(pageHref: string, target: string | URL | undefined): string {
	if (target === undefined) {
		return pageHref;
	}
	const resolved = new URL(target, pageHref);
	if (
		(resolved.protocol !== 'http:' && resolved.protocol !== 'https:') ||
		resolved.username ||
		resolved.password
	) {
		throw new TypeError('The audience route must be an HTTP(S) URL without credentials.');
	}
	return resolved.href;
}
