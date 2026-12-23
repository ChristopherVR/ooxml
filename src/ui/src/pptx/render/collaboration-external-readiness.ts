import type { PptxSlide } from 'ooxml-core/pptx';

import type { CollaborationRole, CollaborationSessionIntent } from '../types';
import type { ExternalCollaborationSession } from './collaboration-external-session';
import { observeExternalCollaborationSession } from './collaboration-external-session';
import type { CollaborationLivePatcher } from './collaboration-live-patch';
import type { CollabLoadOrigin } from './collaboration-load-origin';
import type { ConnectionStatus } from './collaboration-presence';
import { LOCAL_SYNC_ORIGIN, removeDuplicateSlidesInYDoc } from './collaboration-reconcile';
import type { YjsFactories, YTransactionLike } from './collaboration-sync';
import {
	deferCollaborationHydration,
	forgetDeferredHydration,
	hasUnsettledSlides,
} from './collaboration-slide-publisher';
import {
	HOST_MEDIA_LOADED_ORIGIN,
	observeYDocSlides,
	readSlidesFromYDoc,
} from './collaboration-sync';
import type { SyncGate } from './collaboration-sync-gate';

export interface ExternalCollaborationReadinessOptions {
	gate: Pick<SyncGate, 'isOpen' | 'open' | 'reset'>;
	livePatcher?: CollaborationLivePatcher;
	/** Full-deck transaction origin when this binding does not have a live patcher. */
	localOrigin?: object;
	factories: YjsFactories;
	role?: CollaborationRole;
	sessionIntent?: CollaborationSessionIntent;
	/**
	 * The host seeds package-backed rooms; bindings forward the opt-in here.
	 * @internal
	 */
	hostOwnsSeed?: boolean;
	onStatus: (status: ConnectionStatus) => void;
	/**
	 * Show the room's slides and make them the binding's echo baseline. `collaborating` is true
	 * for a change that arrived while this editor could write: edits it has not published yet
	 * stay (`RoomBaseline.adopt`). Otherwise the room's slides replace what is shown.
	 */
	adoptSlides: (slides: PptxSlide[], collaborating: boolean) => void;
	/**
	 * The adopted room slides replaced the deck the user had open (a join, or a room that
	 * replaced a bootstrap load): the binding reports it as a presentation load.
	 */
	onRoomReplacedDeck?: () => void;
	/** Publish the latest local deck; discard a startup echo baseline when seeding. */
	onReady?: (state: { seedEmptyRoom: boolean }) => void;
	/** Revoke pending asynchronous writes before the host can become ready again. */
	onSuspend?: () => void;
	onReadOnlyChange?: (readOnly: boolean) => void;
}

export interface ExternalCollaborationReadiness {
	/** Remove only viewer listeners, without destroying host resources. */
	(): void;
	/** Re-evaluate after a local load or a binding's initial setup. */
	refresh: () => void;
	/** Explicit File > Open may initialize an empty join room. */
	allowLocalLoad: () => void;
	/** Returns true when an authoritative room replaced a bootstrap load. */
	handleLoad: (origin: CollabLoadOrigin) => boolean;
	canWrite: () => boolean;
}

/** One readiness/adoption policy for both full-deck and interim writes. */
export function observeExternalCollaborationReadiness(
	session: ExternalCollaborationSession,
	options: ExternalCollaborationReadinessOptions,
): ExternalCollaborationReadiness {
	const localOrigin = options.livePatcher ?? options.localOrigin ?? LOCAL_SYNC_ORIGIN;
	let active = true;
	let established = false;
	let awaitingJoin = options.sessionIntent === 'join';
	let lastAdopted: string | undefined;
	let lastReadOnly: boolean | undefined;
	let unsubscribe: (() => void) | undefined;
	const canWrite = (): boolean =>
		active && options.gate.isOpen() && session.getSnapshot().synced && options.role !== 'viewer';
	let dedupeQueued = false;
	/**
	 * Two create clients can each find the room empty and seed it before hearing
	 * from the other, which leaves every slide in the merged document twice.
	 * Readers already see one copy (the first); delete the rest so the document
	 * itself converges. Every writer deletes the same copies, so concurrent
	 * clean-ups merge. Deferred so the delete is its own local transaction
	 * rather than a write from inside a Yjs observer.
	 */
	const scheduleDuplicateCleanup = (): void => {
		if (dedupeQueued) {
			return;
		}
		dedupeQueued = true;
		queueMicrotask(() => {
			dedupeQueued = false;
			if (canWrite()) {
				removeDuplicateSlidesInYDoc(session.doc);
			}
		});
	};
	const notifyReadOnly = (): void => {
		const readOnly = !canWrite();
		if (lastReadOnly !== readOnly) {
			lastReadOnly = readOnly;
			options.onReadOnlyChange?.(readOnly);
		}
	};
	const suspend = (): void => {
		const preserveAcceptedEdits = active && established && options.gate.isOpen();
		options.gate.reset();
		options.livePatcher?.configure(null, null);
		if (preserveAcceptedEdits) {
			// Interim local edits already reached the document, not the framework
			// model. Paint them before cancelling the editor; never adopt a partial
			// initial join or an old room during teardown.
			lastAdopted = undefined;
			adopt(readSlidesFromYDoc(session.doc));
		}
		options.onSuspend?.();
		notifyReadOnly();
	};
	const adopt = (slides: PptxSlide[], collaborating = false): void => {
		const serialized = JSON.stringify(slides);
		if (serialized !== lastAdopted) {
			lastAdopted = serialized;
			options.adoptSlides(slides, collaborating);
		}
	};
	const refresh = (): void => {
		if (!active) {
			return;
		}
		const snapshot = session.getSnapshot();
		options.onStatus(snapshot.status);
		if (!snapshot.synced) {
			suspend();
			return;
		}
		if (options.gate.isOpen()) {
			return;
		}
		// Local UI state may have changed while suspended even when room bytes
		// did not. Re-adopt before reopening instead of trusting the old echo.
		lastAdopted = undefined;
		const slides = readSlidesFromYDoc(session.doc);
		if (slides.length > 0) {
			const joined = !established;
			established = true;
			awaitingJoin = false;
			adopt(slides);
			if (joined) {
				options.onRoomReplacedDeck?.();
			}
		} else if (established) {
			adopt(slides);
		} else if (awaitingJoin || options.hostOwnsSeed) {
			suspend();
			return;
		}
		options.livePatcher?.configure(
			options.role === 'viewer' ? null : session.doc,
			options.role === 'viewer' ? null : options.factories,
			// The host owns readiness, so accepted edits cannot wait in our timer.
			true,
			localOrigin,
		);
		options.gate.open();
		notifyReadOnly();
		scheduleDuplicateCleanup();
		options.onReady?.({ seedEmptyRoom: slides.length === 0 && !established });
	};
	const repaintHydratedMedia = (): void => {
		if (!active || !session.getSnapshot().synced || !options.gate.isOpen()) return;
		if (hasUnsettledSlides(session.doc)) {
			deferCollaborationHydration(session.doc, repaintHydratedMedia);
			return;
		}
		const slides = readSlidesFromYDoc(session.doc);
		if (slides.length > 0 || established) adopt(slides, canWrite());
	};
	const unobserve = observeYDocSlides(session.doc, (_events, transaction?: YTransactionLike) => {
		if (!active || !session.getSnapshot().synced) {
			return;
		}
		if (transaction?.origin === HOST_MEDIA_LOADED_ORIGIN) {
			repaintHydratedMedia();
			return;
		}
		const slides = readSlidesFromYDoc(session.doc);
		const local = transaction?.origin === localOrigin;
		const joined = slides.length > 0 && !established && !local;
		if (slides.length > 0) {
			established = true;
			awaitingJoin = false;
		}
		if (local) {
			// A no-op reconciliation of [] must not establish room ownership.
			// Publication need not repaint from the room. A later hydration notice must.
			lastAdopted = undefined;
			return;
		}
		if (hasUnsettledSlides(session.doc)) lastAdopted = undefined;
		if (!options.gate.isOpen()) {
			refresh();
		} else if (slides.length > 0 || established) {
			adopt(slides, !joined && options.role !== 'viewer');
		}
		if (joined) {
			options.onRoomReplacedDeck?.();
		}
		scheduleDuplicateCleanup();
	});
	const dispose = (): void => {
		if (!active) {
			return;
		}
		active = false;
		unsubscribe?.();
		unobserve();
		forgetDeferredHydration(session.doc, repaintHydratedMedia);
		suspend();
	};
	try {
		unsubscribe = observeExternalCollaborationSession(session, refresh);
	} catch (error) {
		dispose();
		throw error;
	}
	return Object.assign(dispose, {
		refresh,
		canWrite,
		handleLoad: (origin: CollabLoadOrigin): boolean => {
			if (!active) {
				return false;
			}
			if (origin === 'user') {
				awaitingJoin = false;
				refresh();
			} else if (session.getSnapshot().synced) {
				const slides = readSlidesFromYDoc(session.doc);
				if (slides.length > 0 || (options.hostOwnsSeed && established)) {
					lastAdopted = undefined;
					adopt(slides);
					options.onRoomReplacedDeck?.();
					return true;
				}
			}
			return false;
		},
		allowLocalLoad: () => {
			awaitingJoin = false;
			refresh();
		},
	});
}
