import type { PptxSlide } from 'ooxml-core/pptx';
import {
	attachCollaborationMedia,
	prepareSlidesForHostMedia,
	readSlidesForExport,
} from 'ooxml-core/pptx/editor/render/collaboration-sync';

import type { CollaborationConfig } from '../types';
import type { CloudDocumentController } from './cloud-open';
import {
	LOCAL_SYNC_ORIGIN,
	reconcileSlidesInYDoc,
	type RoomBaseline,
} from './collaboration-reconcile';
import type { YDocLike, YjsFactories } from './collaboration-sync';
import {
	collaborationMedia,
	HOST_MEDIA_LOADED_ORIGIN,
	observeYDocSlides,
	readSlidesFromYDoc,
} from './collaboration-sync';

/** @internal Install media callbacks for this attachment, leaving any core policy intact on release. */
export function configureViewerCollaborationMedia(
	doc: YDocLike,
	localMediaUrl: (path: string) => string | undefined,
	config?: Pick<CollaborationConfig, 'externalSession' | 'hostMedia'> | null,
): () => void {
	const host = config?.externalSession && config.hostMedia;
	return attachCollaborationMedia(
		doc,
		host
			? {
					localMediaUrl,
					storage: 'host-only',
					...(host.storeMedia && { storeMedia: host.storeMedia }),
					...(host.loadMedia && { loadMedia: host.loadMedia }),
					...(host.preferDataUrls !== undefined && { preferDataUrls: host.preferDataUrls }),
					...(host.maxBytes !== undefined && { maxBytes: host.maxBytes }),
				}
			: { localMediaUrl },
	);
}

const unsettled = new WeakMap<YDocLike, Set<object>>();
const deferredHydration = new WeakMap<YDocLike, Set<() => void>>();

export function hasUnsettledSlides(doc: YDocLike): boolean {
	return Boolean(unsettled.get(doc)?.size);
}

export function deferCollaborationHydration(doc: YDocLike, repaint: () => void): void {
	const callbacks = deferredHydration.get(doc) ?? new Set();
	callbacks.add(repaint);
	deferredHydration.set(doc, callbacks);
}

export function forgetDeferredHydration(doc: YDocLike, repaint: () => void): void {
	deferredHydration.get(doc)?.delete(repaint);
}

/** @internal Return the exact strict-room snapshot to serialize, or reject before writing bytes. */
export function readHostSlidesForSave(doc: YDocLike | null | undefined): PptxSlide[] | undefined {
	if (!doc) return undefined;
	if (hasUnsettledSlides(doc)) throw new Error('Collaboration media changes have not been shared');
	return collaborationMedia(doc).requiresHostStorage() ? readSlidesForExport(doc) : undefined;
}

/** @internal Read the authoritative room at the moment write-back serializes it. */
export function readCollaborationSlidesForSave(doc: YDocLike): PptxSlide[] {
	return readHostSlidesForSave(doc) ?? readSlidesFromYDoc(doc);
}

/** @internal A tracked serializer receives the guarded snapshot rather than re-reading the UI. */
export type CollaborationOutputTracker = <T extends Uint8Array | null>(
	serialize: (roomSlides?: PptxSlide[]) => Promise<T>,
) => Promise<T>;

/** @internal Preserve document tracking and pass through the exact slides checked for export. */
export function trackCollaborationSave(
	track: CloudDocumentController['track'],
	getDoc: () => YDocLike | null | undefined,
): CollaborationOutputTracker {
	return (serialize) => track(async () => serialize(readHostSlidesForSave(getDoc())));
}

interface SlideWrite {
	/** The immutable editor snapshot that determined the write. */
	slides: readonly PptxSlide[];
	/** Recheck edit permission, session identity and local revision just before committing. */
	isCurrent(): boolean;
	onCommitted(): void;
}

/**
 * @internal A binding's full-deck writer. Existing modes still publish synchronously. A
 * host-only room waits for durable storage and never reconciles a candidate over
 * room changes made since the write started. The last accepted deck remains in
 * the room on an error, superseded write or loss of permission.
 */
export function createCollaborationSlidePublisher(
	doc: YDocLike,
	factories: YjsFactories,
	onError: (error: unknown) => void,
	origin: unknown = LOCAL_SYNC_ORIGIN,
	baseline?: RoomBaseline,
) {
	let pending:
		| { controller: AbortController; stop: () => void; slides: SlideWrite['slides'] }
		| undefined;
	const writer = {};
	const markUnsettled = () => {
		const writers = unsettled.get(doc) ?? new Set<object>();
		writers.add(writer);
		unsettled.set(doc, writers);
	};
	const settle = () => {
		if (!unsettled.get(doc)?.delete(writer) || !deferredHydration.get(doc)?.size) return;
		queueMicrotask(() => {
			if (hasUnsettledSlides(doc)) return;
			const callbacks = deferredHydration.get(doc);
			deferredHydration.delete(doc);
			for (const repaint of callbacks ?? []) repaint();
		});
	};
	const abort = () => {
		const obsolete = pending;
		pending = undefined;
		obsolete?.stop();
		obsolete?.controller.abort();
	};
	const cancel = () => {
		abort();
		settle();
	};
	return {
		cancel,
		hasUnsettledDraft: () => unsettled.get(doc)?.has(writer) ?? false,
		/** Whether this call committed synchronously. A hosted write commits via onCommitted. */
		publish(write: SlideWrite): boolean {
			if (!write.isCurrent() || write.slides === pending?.slides) return false;
			const reconcile = () => reconcileSlidesInYDoc(write.slides, doc, factories, origin);
			const commit = () => {
				if (baseline) return baseline.publish(write.slides, reconcile);
				reconcile();
				return true;
			};
			if (!collaborationMedia(doc).requiresHostStorage()) {
				cancel();
				const published = commit();
				if (published) write.onCommitted();
				return published;
			}
			if (baseline?.matches(write.slides)) {
				// The user returned to the accepted state (for example via Undo).
				cancel();
				return false;
			}
			abort();
			const controller = new AbortController();
			const stop = observeYDocSlides(doc, (_events, transaction) => {
				// Cache notifications change what can be drawn, not the shared deck.
				// On a room edit, keep the barrier until the binding adopts the room.
				if (transaction?.origin !== HOST_MEDIA_LOADED_ORIGIN) abort();
			});
			const candidate = { controller, stop, slides: write.slides };
			pending = candidate;
			markUnsettled();
			void (async () => {
				let committed = false;
				try {
					await prepareSlidesForHostMedia(write.slides, doc, controller.signal);
					if (pending !== candidate) return;
					stop();
					pending = undefined;
					if (!write.isCurrent()) return;
					committed = commit();
					if (committed) {
						settle();
						write.onCommitted();
					}
				} catch (error) {
					if (controller.signal.aborted) return;
					if (!committed) {
						stop();
						pending = undefined;
					}
					onError(error);
				}
			})();
			return false;
		},
	};
}
