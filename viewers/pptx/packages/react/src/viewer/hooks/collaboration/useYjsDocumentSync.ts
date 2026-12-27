import type { CollaborationWriteBackState } from 'ooxml-core/collab';
import type {
	CollabLoadOrigin,
	CollaborationConfig,
	CollaborationLivePatcher,
	YTransactionLike,
} from 'ooxml-ui/pptx';
import {
	configureViewerCollaborationMedia,
	continueRoomValues,
	createRoomBaseline,
	createRoomJoinTracker,
	reconcileSlidesInYDoc,
	LOCAL_SYNC_ORIGIN,
	readSlidesFromYDoc,
	observeYDocSlides,
	shouldRoomSlidesReplaceLoad,
} from 'ooxml-ui/pptx';
/** Synchronize viewer slides with the shared granular Yjs slide schema. */
import type { PptxElement, PptxHandlerSaveOptions, PptxSlide } from 'pptx-viewer-core';
import { useEffect, useRef, useState } from 'react';
import type { Doc as YDoc } from 'yjs';

import { showRoomSlides } from './show-room-slides';
import { useCollaborationWriteBack } from './useCollaborationWriteBack';
import { useExternalDocumentSync } from './useExternalDocumentSync';

export interface UseYjsDocumentSyncInput {
	doc: YDoc | null;
	slides: PptxSlide[];
	templateElementsBySlideId: Record<string, PptxElement[]>;
	setSlides: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
	isConnected: boolean;
	isSynced?: boolean;
	config?: Pick<
		CollaborationConfig,
		| 'role'
		| 'onWriteBack'
		| 'writeBackDebounceMs'
		| 'writeBackRetry'
		| 'externalSession'
		| 'sessionIntent'
		| 'packageBackedMedia'
		| 'hostMedia'
	>;
	getSourceBytes?: () => Uint8Array | null;
	/** The open presentation, whose macros the owner's write-back waits for. */
	getHandler?: () => object | null | undefined;
	getSaveOptions?: () => PptxHandlerSaveOptions;
	loadVersion?: number;
	loadOrigin?: CollabLoadOrigin;
	/** External readiness owns this channel together with full-deck writes. */
	livePatcher?: CollaborationLivePatcher;
	/** A Design gallery preview shows: the slides are not the deck's, so they are not published. */
	isPaused?: () => boolean;
	onReadOnlyChange?: (readOnly: boolean) => void;
	/** Receives the owner's write-back status (undefined when the session ends). */
	onWriteBackStatus?: (state: CollaborationWriteBackState | undefined) => void;
	/** The room's slides replaced the open deck (a join): the binding counts it as a presentation load. */
	onRoomReplacedDeck?: () => void;
	/** The URLs this viewer plays its audio and video from, so the room can carry their bytes. */
	mediaDataUrls?: ReadonlyMap<string, string>;
}

export function useYjsDocumentSync(input: UseYjsDocumentSyncInput): void {
	const {
		doc,
		slides,
		setSlides,
		isConnected,
		isSynced = true,
		config,
		loadVersion = 0,
		loadOrigin = 'user',
	} = input;
	const external = Boolean(config?.externalSession);
	// A dependency below: the same slides are published once the preview over them ends.
	const paused = input.isPaused?.() ?? false;
	const latestMedia = useRef(input);
	latestMedia.current = input;
	const hostsMedia = Boolean(config?.hostMedia);
	// Once per room, before any effect below reads or writes its slides.
	useEffect(() => {
		if (doc) {
			continueRoomValues(doc, latestMedia.current.slides);
			return configureViewerCollaborationMedia(
				doc,
				(path) => latestMedia.current.mediaDataUrls?.get(path),
				latestMedia.current.config,
				() => latestMedia.current.getHandler?.(),
			);
		}
	}, [
		doc,
		config?.externalSession,
		hostsMedia,
		config?.hostMedia?.loadMedia,
		config?.hostMedia?.storeMedia,
		config?.hostMedia?.maxBytes,
		config?.hostMedia?.preferDataUrls,
	]);
	const scheduleWriteBack = useCollaborationWriteBack(input);
	useExternalDocumentSync(input, scheduleWriteBack);
	const [baseline] = useState(createRoomBaseline);
	const superseded = useRef<PptxSlide[] | null>(null);
	const latestSlides = useRef(slides);
	latestSlides.current = slides;
	const lastLoad = useRef(loadVersion);
	const revision = useRef(0);
	const [join] = useState(createRoomJoinTracker);
	const latestInput = useRef(input);
	latestInput.current = input;
	const replacedDeck = (): void => latestInput.current.onRoomReplacedDeck?.();

	useEffect(() => {
		if (external || !doc) {
			return;
		}
		baseline.reset();
		superseded.current = null;
		revision.current++;
		join.attached(latestInput.current.config?.sessionIntent);
	}, [doc, external, join, baseline]);

	useEffect(() => {
		if (external || !doc || !isConnected) {
			return;
		}
		const adopt = (collaborating = false): void => {
			const remote = readSlidesFromYDoc(doc);
			if (!remote.length) {
				return;
			}
			if (baseline.matches(remote)) {
				return;
			}
			const merge = baseline.adopt(remote);
			superseded.current = latestSlides.current;
			revision.current++;
			// A deck that was loaded but not handled yet is not an edit of the room's slides.
			const { config: current, loadVersion: loaded = 0 } = latestInput.current;
			if (current?.role === 'viewer' || loaded !== lastLoad.current) {
				setSlides(remote);
			} else if (collaborating) {
				showRoomSlides(setSlides, merge);
			} else {
				setSlides(merge);
			}
			if (join.adopted()) {
				replacedDeck();
			}
		};
		const unobserve = observeYDocSlides(doc, (_events, transaction?: YTransactionLike) => {
			if (transaction?.origin === LOCAL_SYNC_ORIGIN) {
				return;
			}
			adopt(true);
			scheduleWriteBack();
		});
		adopt();
		const revokeWrites = (): void => {
			revision.current++;
		};
		return () => {
			unobserve();
			revokeWrites();
		};
	}, [external, doc, isConnected, setSlides, scheduleWriteBack, join, baseline]);

	useEffect(() => {
		if (external || loadVersion === lastLoad.current) {
			return;
		}
		lastLoad.current = loadVersion;
		join.loaded(loadOrigin);
		if (!doc || !isConnected) {
			return;
		}
		const room = readSlidesFromYDoc(doc);
		if (shouldRoomSlidesReplaceLoad(loadOrigin, room.length)) {
			baseline.take(room);
			superseded.current = latestSlides.current;
			revision.current++;
			setSlides(room);
			join.adopted();
			replacedDeck();
		}
	}, [external, loadVersion, loadOrigin, doc, isConnected, setSlides, join, baseline]);

	useEffect(() => {
		if (
			external ||
			!doc ||
			!isConnected ||
			!isSynced ||
			config?.role === 'viewer' ||
			!slides.length ||
			slides === superseded.current ||
			!join.mayWrite() ||
			paused
		) {
			return;
		}
		if (baseline.matches(slides)) {
			return;
		}
		let cancelled = false;
		const token = revision.current;
		void (async () => {
			const Y = await import('yjs');
			if (cancelled || token !== revision.current || loadVersion !== lastLoad.current) {
				return;
			}
			baseline.publish(slides, () =>
				reconcileSlidesInYDoc(slides, doc, {
					createMap: () => new Y.Map(),
					createArray: () => new Y.Array(),
					createText: () => new Y.Text(),
				}),
			);
			join.wrote();
			scheduleWriteBack();
		})();
		return () => {
			cancelled = true;
		};
	}, [
		external,
		doc,
		slides,
		isConnected,
		isSynced,
		config?.role,
		loadVersion,
		scheduleWriteBack,
		join,
		baseline,
		paused,
	]);
}
