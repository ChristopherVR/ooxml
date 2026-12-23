import type { CollaborationWriteBackState } from 'ooxml-core/collab';
import type {
	CollaborationConfig,
	ConnectionStatus,
	ExternalCollaborationReadiness,
	YDocLike,
	YjsFactories,
} from 'ooxml-ui/pptx';
import type { SyncGate } from 'ooxml-ui/pptx';
import {
	configureCollaborationMedia,
	continueRoomValues,
	createCollaborationLivePatcher,
	createRoomBaseline,
	createRoomJoinTracker,
	createSyncGate,
	createWriteBackScheduler,
	LOCAL_SYNC_ORIGIN,
	observeExternalCollaborationReadiness,
	observeYDocSlides,
	readSlidesFromYDoc,
	reconcileSlidesInYDoc,
} from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { ref, watch } from 'vue';

import { watchLoadAdoption } from './collaboration-load-adoption';
import type { UseCollaborationOptions } from './collaboration-types';
import { buildSaveSlides } from './template-editing';

/** Vue watches around the shared external readiness and document policy. */
export function useCollaborationDocumentSync(
	options: UseCollaborationOptions,
	status: { value: ConnectionStatus },
) {
	const readOnly = ref(false);
	/** True once the first-write gate is open (the first exchange with the room finished). */
	const synced = ref(false);
	/** The owner's write-back status, as the scheduler reports it. */
	const writeBackState = ref<CollaborationWriteBackState | undefined>(undefined);
	const livePatcher = createCollaborationLivePatcher();
	const join = createRoomJoinTracker();
	let doc: YDocLike | null = null;
	let factories: YjsFactories | null = null;
	let config: CollaborationConfig | null = null;
	let applyingRemote = false;
	const baseline = createRoomBaseline();
	let external: ExternalCollaborationReadiness | null = null;
	let unobserve: (() => void) | null = null;
	const writeBack = createWriteBackScheduler({
		getYDoc: () => doc,
		serialize: options.serialize,
		getSourceBytes: options.getSourceBytes,
		getTemplateElements: options.getTemplateElements,
		mergeTemplateElements: buildSaveSlides,
		getSaveOptions: options.getSaveOptions,
		onWriteBackStatus: () => {
			writeBackState.value = writeBack.getState();
		},
	});
	const baseGate = createSyncGate(() => {
		synced.value = true;
		flush();
	});
	const gate: SyncGate = {
		...baseGate,
		reset: () => {
			baseGate.reset();
			synced.value = false;
		},
	};

	function flush(): void {
		if (!doc || !factories || !config || applyingRemote || !gate.isOpen()) {
			return;
		}
		if (options.slidesPaused?.()) {
			return;
		}
		if (
			config.role === 'viewer' ||
			(config.externalSession && !config.externalSession.getSnapshot().synced) ||
			(!config.externalSession && !join.mayWrite())
		) {
			return;
		}
		const [slides, room, types] = [options.slides.value, doc, factories];
		if (baseline.publish(slides, () => reconcileSlidesInYDoc(slides, room, types))) {
			join.wrote();
			writeBack.schedule(config);
		}
	}
	function adopt(slides: PptxSlide[], collaborating = false): void {
		// Edits not published yet stay; the slides watch then publishes them.
		const merge = baseline.adopt(slides);
		const local = options.getHeldDeck?.()?.slides ?? options.slides.value;
		const shown = collaborating ? merge(local) : slides;
		applyingRemote = true;
		try {
			options.onRemoteSlides(shown);
		} finally {
			applyingRemote = false;
		}
	}
	function adoptRoom(slides: PptxSlide[], collaborating = false): void {
		adopt(slides, collaborating);
		if (join.adopted()) {
			options.onRoomReplacedDeck?.();
		}
	}
	function begin(next: CollaborationConfig): void {
		config = next;
		readOnly.value = next.role === 'viewer' || Boolean(next.externalSession);
	}
	function attach(nextDoc: YDocLike, nextFactories: YjsFactories): void {
		doc = nextDoc;
		factories = nextFactories;
		// Before the room's slides are read or written.
		continueRoomValues(nextDoc, options.getHeldDeck?.()?.slides ?? options.slides.value);
		configureCollaborationMedia(nextDoc, {
			localMediaUrl: (path) => options.getMediaDataUrls?.().get(path),
		});
		if (!config) {
			return;
		}
		const activeConfig = config;
		if (activeConfig.externalSession) {
			external = observeExternalCollaborationReadiness(activeConfig.externalSession, {
				gate,
				livePatcher,
				factories,
				role: activeConfig.role,
				sessionIntent: activeConfig.sessionIntent,
				hostOwnsSeed: activeConfig.packageBackedMedia,
				onStatus: (value) => {
					status.value = value;
				},
				adoptSlides: (slides, collaborating) => {
					adopt(slides, collaborating);
					writeBack.schedule(activeConfig);
				},
				onRoomReplacedDeck: options.onRoomReplacedDeck,
				onReady: ({ seedEmptyRoom }) => {
					if (seedEmptyRoom) {
						baseline.reset();
					}
					flush();
				},
				onSuspend: () => writeBack.cancel(),
				onReadOnlyChange: (value) => {
					readOnly.value = value;
				},
			});
			return;
		}
		livePatcher.configure(activeConfig.role === 'viewer' ? null : doc, factories);
		join.attached(activeConfig.sessionIntent);
		unobserve = observeYDocSlides(doc, (_events, transaction) => {
			if (transaction?.origin === LOCAL_SYNC_ORIGIN || applyingRemote || !doc) {
				return;
			}
			const remote = readSlidesFromYDoc(doc);
			if (!remote.length) {
				return;
			}
			adoptRoom(remote, activeConfig.role !== 'viewer');
			writeBack.schedule(activeConfig);
		});
		// A provider may have synchronized before its observer was attached.
		const initial = readSlidesFromYDoc(doc);
		if (initial.length) {
			adoptRoom(initial);
		}
	}

	const stopWatch = watch(options.slides, flush, { deep: false });
	const stopBuiltinLoad = options.loadVersion
		? watchLoadAdoption({
				loadVersion: options.loadVersion,
				getYDoc: () => doc,
				isConnected: () => !config?.externalSession && status.value === 'connected',
				getLoadOrigin: options.getLoadOrigin,
				adoptDocSlides: (slides) => adoptRoom(slides),
				onLoaded: (origin) => join.loaded(origin),
			})
		: null;
	const stopExternalLoad = options.loadVersion
		? watch(
				options.loadVersion,
				() => {
					external?.handleLoad(options.getLoadOrigin?.() ?? 'user');
				},
				{ flush: 'sync' },
			)
		: null;

	function stop(): void {
		external?.();
		external = null;
		unobserve?.();
		unobserve = null;
		gate.reset();
		writeBack.cancel();
		writeBackState.value = undefined;
		livePatcher.configure(null, null);
		doc = null;
		factories = null;
		config = null;
		applyingRemote = false;
		baseline.reset();
		readOnly.value = false;
	}
	return {
		readOnly,
		synced,
		writeBackState,
		livePatcher,
		gate,
		begin,
		attach,
		stop,
		dispose: () => {
			stop();
			stopWatch();
			stopBuiltinLoad?.();
			stopExternalLoad?.();
		},
	};
}
