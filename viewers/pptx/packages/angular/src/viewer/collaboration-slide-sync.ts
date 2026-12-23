/**
 * collaboration-slide-sync.ts: the granular local<->doc slide sync engine for
 * the Angular `CollaborationService`, extracted so the service stays within the
 * repo's 300 LOC ceiling.
 *
 * Owns the first-write gate plus the echo-dedupe bookkeeping (`baseline`,
 * `applyingRemote`, `pendingBroadcast`) and the broadcast / remote-apply /
 * post-load-adoption logic. The service keeps provider + awareness ownership
 * and binds this engine to the live doc for the duration of a session.
 */

import { signal } from '@angular/core';
import type {
	CollabLoadOrigin,
	CollaborationSessionIntent,
	RoomJoinTracker,
	SyncGate,
	YDocLike,
	YjsFactories,
	YTransactionLike,
} from 'ooxml-ui/pptx';
import {
	createRoomBaseline,
	createCollaborationSlidePublisher,
	createRoomJoinTracker,
	createSyncGate,
	LOCAL_SYNC_ORIGIN,
	readSlidesFromYDoc,
	shouldRoomSlidesReplaceLoad,
	YDOC_SLIDES_KEY,
} from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';

/** Live-session references the engine writes into, set on connect. */
export interface SlideSyncBinding {
	ydoc: YDocLike;
	factories: YjsFactories;
	readOnly?: boolean;
	external?: boolean;
	canPublish?: () => boolean;
	onMediaWriteError?: (error: unknown) => void;
	localOrigin?: unknown;
	/** A `join` session waits for the room's slides before writing its own (`RoomJoinTracker`). */
	sessionIntent?: CollaborationSessionIntent;
	/** The slides the editor shows now, including an edit not broadcast yet. */
	getSlides?: () => readonly PptxSlide[];
	/**
	 * A Design gallery preview shows: nothing is published. The editor broadcasts the real slides
	 * when it ends, which also covers a write that was due meanwhile (the gate opening).
	 */
	isPaused?: () => boolean;
	/** Apply remotely-authored slides to viewer state. */
	onRemoteSlides: ((slides: PptxSlide[]) => void) | null;
	/**
	 * The room's slides replaced the open deck (a join). Only an owned session reports it here;
	 * a borrowed one's readiness observer reports its own.
	 */
	onRoomReplacedDeck?: (() => void) | null;
	/** Schedule an owner-role write-back after a doc mutation. */
	scheduleWriteBack: () => void;
}

export class SlideSyncEngine {
	/**
	 * First-write gate: local broadcasts are suppressed (captured as pending)
	 * until the provider confirms its initial sync or the grace period lifts the
	 * gate, so a late joiner never seeds its placeholder deck into a room whose
	 * real content has not arrived yet.
	 */
	readonly gate: SyncGate = this.#reportingGate();
	/** True while the first-write gate is open (the first exchange with the room finished). */
	readonly synced = signal(false);
	/** Called whenever the first-write gate opens or resets. */
	onGateChange: (() => void) | null = null;

	#reportingGate(): SyncGate {
		const base = createSyncGate(() => {
			this.synced.set(true);
			this.#flushPending();
			this.onGateChange?.();
		});
		return {
			...base,
			reset: () => {
				base.reset();
				this.synced.set(false);
				this.onGateChange?.();
			},
		};
	}

	#binding: SlideSyncBinding | null = null;
	readonly #baseline = createRoomBaseline();
	#publisher: ReturnType<typeof createCollaborationSlidePublisher> | null = null;
	#applyingRemote = false;
	#pending: readonly PptxSlide[] | null = null;
	#current: readonly PptxSlide[] = [];
	#join: RoomJoinTracker = createRoomJoinTracker();

	/** Attach the engine to a freshly connected session's doc. */
	bind(binding: SlideSyncBinding): void {
		this.#publisher?.cancel();
		this.#binding = binding;
		this.#publisher = createCollaborationSlidePublisher(
			binding.ydoc,
			binding.factories,
			(error) => binding.onMediaWriteError?.(error),
			binding.localOrigin,
			this.#baseline,
		);
		this.#join = createRoomJoinTracker();
		if (!binding.external) {
			this.#join.attached(binding.sessionIntent);
		}
	}

	/** Clear all per-session state (call on disconnect). */
	reset(): void {
		this.gate.reset();
		this.#binding = null;
		this.cancelPending();
		this.#publisher = null;
		this.#baseline.reset();
		this.#applyingRemote = false;
		this.#current = [];
	}

	/**
	 * Record the current local deck as the sync baseline so the first (unchanged)
	 * broadcast after connecting is suppressed. Call right after connect for a
	 * joiner whose local deck is a placeholder awaiting remote sync, so it never
	 * overwrites the shared document before receiving it.
	 */
	seedBaseline(slides: readonly PptxSlide[]): void {
		this.#current = slides;
		this.#baseline.take(slides, false);
	}

	/** A ready empty create room must publish even when startup seeded an echo baseline. */
	publishCurrent(seedEmptyRoom: boolean): void {
		if (seedEmptyRoom) {
			this.#baseline.reset();
		}
		this.broadcast(this.#current);
	}

	/** Drop a queued write when host readiness is revoked; keep the displayed deck. */
	cancelPending(): void {
		this.#pending = null;
		this.#publisher?.cancel();
	}

	/**
	 * Apply slides selected by the shared readiness policy, including an empty room. While
	 * `collaborating`, edits not published yet stay in the editor, whose next broadcast (or the
	 * gate, once it opens) publishes them.
	 */
	adoptSlides(slides: PptxSlide[], collaborating = false): void {
		const keepEdits = collaborating && !this.#publisher?.hasUnsettledDraft();
		this.cancelPending();
		const current = this.#binding?.getSlides?.() ?? this.#current;
		const merge = this.#baseline.adopt(slides);
		const shown = keepEdits ? merge(current) : slides;
		this.#current = shown;
		this.#pending = shown === slides ? null : shown;
		this.#applyingRemote = true;
		try {
			this.#binding?.onRemoteSlides?.(shown);
		} finally {
			this.#applyingRemote = false;
		}
		if (slides.length > 0 && this.#join.adopted()) {
			this.#binding?.onRoomReplacedDeck?.();
		}
		this.#binding?.scheduleWriteBack();
	}

	/**
	 * Broadcast the local slide set to peers, reconciling only what changed into
	 * the pptx:slides Y.Array. An empty deck is never written (so a late-joiner
	 * that has not yet received the doc cannot clobber it), an unchanged deck is
	 * skipped, and while the gate is shut the deck is held as pending.
	 */
	broadcast(slides: readonly PptxSlide[]): void {
		if (this.#binding?.isPaused?.()) {
			return;
		}
		if (!this.#applyingRemote) {
			this.#current = slides;
		}
		const b = this.#binding;
		if (
			!b ||
			b.readOnly ||
			this.#applyingRemote ||
			(!b.external && (slides.length === 0 || !this.#join.mayWrite()))
		) {
			return;
		}
		if (!this.gate.isOpen()) {
			this.#pending = slides;
			return;
		}
		this.#publisher?.publish({
			slides,
			isCurrent: () =>
				this.#binding === b &&
				this.#current === slides &&
				!this.#applyingRemote &&
				!b.isPaused?.() &&
				this.gate.isOpen() &&
				(b.canPublish?.() ?? true),
			onCommitted: () => {
				this.#join.wrote();
				b.scheduleWriteBack();
			},
		});
	}

	/** Handle a remote Y.Doc change, skipping our own local-origin transactions. */
	onRemoteChange(transaction?: YTransactionLike): void {
		const b = this.#binding;
		if (transaction?.origin === LOCAL_SYNC_ORIGIN || this.#applyingRemote || !b) {
			return;
		}
		const remote = readSlidesFromYDoc(b.ydoc);
		if (remote.length === 0) {
			return;
		}
		// Suppress the echo: record what we just applied so the subsequent local
		// broadcast (driven by the editor signal) is a no-op.
		this.adoptSlides(remote, !b.readOnly);
	}

	/**
	 * Re-adopt the shared document's slides after a local content load committed
	 * a parsed deck to viewer state. The load pipeline applies its deck
	 * unconditionally, so a load finishing AFTER the room's slides were applied
	 * (a late joiner's bootstrap deck parsing slower than the doc sync) would
	 * clobber the synced state, and with the doc itself unchanged the observer
	 * never re-fires. When the room already has slides they win, re-applied
	 * through `onRemoteSlides` and recorded as the baseline (bypassing the JSON
	 * dedupe) so the follow-up local broadcast is a no-op. An empty room means
	 * this client is the seeder. Returns true when the doc was adopted.
	 *
	 * Only a BOOTSTRAP deck loses this argument. A file the user opened during
	 * the session is what they asked for: replacing it left the room's starter
	 * deck on screen and lost the file entirely (`shouldRoomSlidesReplaceLoad`).
	 */
	adoptDocAfterLoad(origin: CollabLoadOrigin = 'user'): boolean {
		const b = this.#binding;
		if (!b) {
			return false;
		}
		this.#join.loaded(origin);
		const docSlides = readSlidesFromYDoc(b.ydoc);
		if (!shouldRoomSlidesReplaceLoad(origin, docSlides.length)) {
			return false;
		}
		this.adoptSlides(docSlides);
		return true;
	}

	/**
	 * Perform the deferred first broadcast once the gate opens. When the doc is
	 * still empty (fresh room, or nobody else present), clear the baseline so the
	 * pending deck actually seeds it; when remote content already arrived, the
	 * pending deck matches the applied baseline and the write is a no-op.
	 */
	#flushPending(): void {
		const b = this.#binding;
		const pending = this.#pending;
		this.#pending = null;
		if (!pending || !b) {
			return;
		}
		if (b.ydoc.getArray(YDOC_SLIDES_KEY).length === 0) {
			this.#baseline.reset();
		}
		this.broadcast(pending);
	}
}
