import type { ExternalCollaborationReadiness, YjsFactories } from 'ooxml-ui/pptx';
import {
	createRoomBaseline,
	createSyncGate,
	createSnapshotTextPositions,
	createCollaborationSlidePublisher,
	observeExternalCollaborationReadiness,
} from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { useEffect, useRef } from 'react';

import { showRoomSlides } from './show-room-slides';
import type { UseYjsDocumentSyncInput } from './useYjsDocumentSync';

/** React state/commit wiring over the shared host readiness policy. */
export function useExternalDocumentSync(
	input: UseYjsDocumentSyncInput,
	scheduleWriteBack: () => void,
): void {
	const latest = useRef(input);
	latest.current = input;
	const controller = useRef<ExternalCollaborationReadiness | null>(null);
	const publish = useRef<(slides?: PptxSlide[]) => void>(() => {});
	const lastLoad = useRef(input.loadVersion ?? 0);
	const session = input.config?.externalSession;
	const role = input.config?.role;
	const intent = input.config?.sessionIntent;
	const packageBackedMedia = input.config?.packageBackedMedia;
	const { doc, isConnected, livePatcher } = input;
	useEffect(() => {
		if (!session || !doc || !isConnected) {
			return;
		}
		latest.current.onReadOnlyChange?.(true);
		let active = true;
		let revision = 0;
		const baseline = createRoomBaseline();
		let superseded: PptxSlide[] | null = null;
		const initialLoad = latest.current.loadVersion ?? 0;
		const gate = createSyncGate(() => {});
		const localOrigin = livePatcher ?? {};
		let publisher: ReturnType<typeof createCollaborationSlidePublisher> | undefined;
		const adopt = (slides: PptxSlide[], collaborating: boolean): void => {
			const keepEdits = collaborating && !publisher?.hasUnsettledDraft();
			publisher?.cancel();
			const merge = baseline.adopt(slides);
			revision++;
			superseded = latest.current.slides;
			// A deck that was loaded but not handled yet is not an edit of the room's slides.
			if (keepEdits && (latest.current.loadVersion ?? 0) === lastLoad.current) {
				showRoomSlides(latest.current.setSlides, merge);
			} else {
				latest.current.setSlides(slides);
			}
			scheduleWriteBack();
		};
		void (async () => {
			const Y = await import('yjs');
			if (!active) {
				return;
			}
			const factories: YjsFactories = {
				createMap: () => new Y.Map(),
				createArray: () => new Y.Array(),
				createText: () => new Y.Text(),
				createTextPositions: (text) =>
					createSnapshotTextPositions(text, {
						read: () => Y.snapshot(doc),
						equal: Y.equalSnapshots,
						subscribeBeforeObservers: (listener) => {
							doc.on('beforeObserverCalls', listener);
							return () => doc.off('beforeObserverCalls', listener);
						},
					}),
			};
			publisher = createCollaborationSlidePublisher(
				doc,
				factories,
				(error) => latest.current.config?.hostMedia?.onWriteError(error),
				localOrigin,
				baseline,
			);
			publish.current = (nextSlides) => {
				const slides = nextSlides ?? latest.current.slides;
				const { loadVersion = 0 } = latest.current;
				const token = revision;
				queueMicrotask(() => {
					publisher?.publish({
						slides,
						isCurrent: () =>
							active &&
							Boolean(controller.current?.canWrite()) &&
							token === revision &&
							slides !== superseded &&
							!latest.current.isPaused?.() &&
							loadVersion === lastLoad.current &&
							slides === latest.current.slides,
						onCommitted: scheduleWriteBack,
					});
				});
			};
			controller.current = observeExternalCollaborationReadiness(session, {
				gate,
				factories,
				livePatcher,
				localOrigin,
				role,
				sessionIntent: intent,
				hostOwnsSeed: packageBackedMedia,
				onStatus: () => {},
				adoptSlides: adopt,
				onRoomReplacedDeck: () => latest.current.onRoomReplacedDeck?.(),
				onSuspend: () => {
					revision++;
					publisher?.cancel();
				},
				onReadOnlyChange: (readOnly) => latest.current.onReadOnlyChange?.(readOnly),
				onReady: ({ seedEmptyRoom }) => {
					if (seedEmptyRoom) {
						baseline.reset();
					}
					publish.current();
				},
			});
			if ((latest.current.loadVersion ?? 0) !== initialLoad) {
				controller.current.handleLoad(latest.current.loadOrigin ?? 'user');
			}
		})();
		return () => {
			active = false;
			revision++;
			publisher?.cancel();
			controller.current?.();
			controller.current = null;
			publish.current = () => {};
		};
	}, [session, doc, isConnected, role, intent, livePatcher, packageBackedMedia, scheduleWriteBack]);

	useEffect(() => {
		if (typeof input.isSynced === 'boolean') {
			controller.current?.refresh();
		}
	}, [input.isSynced]);

	// A dependency: the same slides are published once the preview over them ends.
	const paused = input.isPaused?.() ?? false;
	useEffect(() => {
		const version = input.loadVersion ?? 0;
		if (version !== lastLoad.current) {
			lastLoad.current = version;
			controller.current?.handleLoad(input.loadOrigin ?? 'user');
		}
		publish.current(input.slides);
	}, [input.slides, input.loadVersion, input.loadOrigin, paused]);
}
