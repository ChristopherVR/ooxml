import type { CollaborationWriteBackState } from 'ooxml-core/collab';
import type {
	CollabLoadOrigin,
	CollaborationConfig,
	ConnectionStatus,
	ExternalCollaborationReadiness,
	SyncGate,
	YDocLike,
	YjsFactories,
} from 'ooxml-ui/pptx';
import {
	configureViewerCollaborationMedia,
	continueRoomValues,
	createCollaborationLivePatcher,
	createRoomBaseline,
	createCollaborationSlidePublisher,
	createRoomJoinTracker,
	createSyncGate,
	createWriteBackScheduler,
	observeExternalCollaborationReadiness,
	readSlidesFromYDoc,
} from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';

import type { CollaborationDeps } from './collaboration-deps';
import {
	adoptDocSlidesAfterLoad,
	observeRemoteSlides,
	publishLocalSlides,
} from './collaboration-remote-sync';

/** Svelte state around the shared external-document readiness controller. */
export class CollaborationDocument {
	readOnly = $state(false);
	readonly livePatcher = createCollaborationLivePatcher();
	/** True once the first-write gate is open (the first exchange with the room finished). */
	synced = $state(false);
	/** The owner's write-back status, as the scheduler reports it (reactive). */
	writeBack = $state<CollaborationWriteBackState | undefined>(undefined);
	/** How many times a room's slides replaced the open deck (a join), reactive. */
	roomJoins = $state(0);
	#join = createRoomJoinTracker();
	readonly #baseGate = createSyncGate(() => {
		this.synced = true;
		this.flush();
	});
	readonly gate: SyncGate = {
		...this.#baseGate,
		reset: () => {
			this.#baseGate.reset();
			this.synced = false;
		},
	};
	readonly #deps: CollaborationDeps;
	readonly #setStatus: (status: ConnectionStatus) => void;
	#doc: YDocLike | null = null;
	#factories: YjsFactories | null = null;
	#config: CollaborationConfig | null = null;
	#applyingRemote = false;
	readonly #baseline = createRoomBaseline();
	#external: ExternalCollaborationReadiness | null = null;
	#publisher: ReturnType<typeof createCollaborationSlidePublisher> | null = null;
	#releaseMedia: (() => void) | undefined;
	#unobserve: (() => void) | null = null;
	readonly #writeBack = createWriteBackScheduler({
		getYDoc: () => this.#doc,
		getSourceBytes: () => this.#deps.getSourceBytes?.() ?? null,
		getHandler: () => this.#deps.getHandler?.(),
		getSaveOptions: () => this.#deps.getSaveOptions?.(),
		onWriteBackStatus: () => {
			this.writeBack = this.#writeBack.getState();
		},
	});
	constructor(deps: CollaborationDeps, setStatus: (status: ConnectionStatus) => void) {
		this.#deps = deps;
		this.#setStatus = setStatus;
	}
	begin(config: CollaborationConfig): void {
		this.#config = config;
		this.readOnly = config.role === 'viewer' || Boolean(config.externalSession);
	}
	attach(doc: YDocLike, factories: YjsFactories): void {
		this.#doc = doc;
		this.#factories = factories;
		// Before the room's slides are read or written.
		continueRoomValues(doc, this.#deps.getSlides());
		this.#releaseMedia?.();
		this.#releaseMedia = configureViewerCollaborationMedia(
			doc,
			(path) => this.#deps.getMediaDataUrls?.().get(path),
			this.#config,
			() => this.#deps.getHandler?.(),
		);
		const config = this.#config;
		if (!config) {
			return;
		}
		if (config.externalSession) {
			this.#publisher?.cancel();
			this.#publisher = createCollaborationSlidePublisher(
				doc,
				factories,
				(error) => config.hostMedia?.onWriteError(error),
				this.livePatcher,
				this.#baseline,
			);
			this.#external = observeExternalCollaborationReadiness(config.externalSession, {
				gate: this.gate,
				livePatcher: this.livePatcher,
				factories,
				role: config.role,
				sessionIntent: config.sessionIntent,
				hostOwnsSeed: config.packageBackedMedia,
				onStatus: this.#setStatus,
				adoptSlides: (slides, collaborating) => {
					this.#adopt(slides, collaborating);
					this.#writeBack.schedule(config);
				},
				onRoomReplacedDeck: () => {
					this.roomJoins += 1;
				},
				onReady: ({ seedEmptyRoom }) => {
					if (seedEmptyRoom) {
						this.#baseline.reset();
					}
					this.flush();
				},
				onSuspend: () => {
					this.#publisher?.cancel();
					this.#writeBack.cancel();
				},
				onReadOnlyChange: (readOnly) => {
					this.readOnly = readOnly;
				},
			});
			return;
		}
		this.livePatcher.configure(config.role === 'viewer' ? null : doc, factories);
		this.#join.attached(config.sessionIntent);
		this.#unobserve = observeRemoteSlides(doc, config, this.#remoteDeps());
		const initial = readSlidesFromYDoc(doc);
		if (initial.length) {
			this.#adopt(initial);
		}
	}
	#remoteDeps() {
		return {
			isApplyingRemote: () => this.#applyingRemote,
			getSlides: () => this.#deps.getSlides(),
			baseline: this.#baseline,
			setApplyingRemote: (value: boolean) => {
				this.#applyingRemote = value;
			},
			applyRemoteSlides: (slides: PptxSlide[]) => this.#applyRoomSlides(slides),
			scheduleWriteBack: (config: CollaborationConfig) => this.#writeBack.schedule(config),
		};
	}
	#adopt(slides: PptxSlide[], collaborating = false): void {
		const merge = this.#baseline.adopt(slides);
		const shown = collaborating ? merge(this.#deps.getSlides()) : slides;
		this.#publisher?.roomAdopted(shown !== slides);
		this.#applyingRemote = true;
		try {
			this.#applyRoomSlides(shown);
		} finally {
			this.#applyingRemote = false;
		}
	}
	#applyRoomSlides(slides: PptxSlide[]): void {
		this.#deps.applyRemoteSlides(slides);
		if (slides.length > 0 && this.#join.adopted()) {
			this.roomJoins += 1;
		}
	}
	adoptAfterLoad(origin: CollabLoadOrigin): void {
		if (this.#external) {
			this.#external.handleLoad(origin);
		} else if (this.#doc) {
			this.#join.loaded(origin);
			adoptDocSlidesAfterLoad(this.#doc, this.#remoteDeps(), origin);
			if (origin === 'user') {
				this.flush();
			}
		}
	}
	flush(slides: PptxSlide[] = this.#deps.getSlides()): void {
		if (!this.gate.isOpen() || (!this.#config?.externalSession && !this.#join.mayWrite())) {
			return;
		}
		const config = this.#config;
		const external = config?.externalSession;
		if (external) {
			if (!external.getSnapshot().synced || this.#applyingRemote || config.role === 'viewer')
				return;
			const serialized = JSON.stringify(slides);
			this.#publisher?.publish({
				slides,
				isCurrent: () =>
					this.#config === config &&
					this.gate.isOpen() &&
					external.getSnapshot().synced &&
					!this.#applyingRemote &&
					serialized === JSON.stringify(this.#deps.getSlides()),
				onCommitted: () => {
					this.#join.wrote();
					this.#writeBack.schedule(config);
				},
			});
			return;
		}
		const published = publishLocalSlides({
			slides,
			ydoc: this.#doc,
			factories: this.#factories,
			applyingRemote: this.#applyingRemote,
			role: this.#config?.role,
			baseline: this.#baseline,
		});
		if (!published) {
			return;
		}
		this.#join.wrote();
		if (this.#config) {
			this.#writeBack.schedule(this.#config);
		}
	}
	stop(): void {
		this.#external?.();
		this.#external = null;
		this.#publisher?.cancel();
		this.#publisher = null;
		this.#unobserve?.();
		this.#unobserve = null;
		this.#writeBack.cancel();
		this.#releaseMedia?.();
		this.#releaseMedia = undefined;
		this.writeBack = undefined;
		this.gate.reset();
		this.livePatcher.configure(null, null);
		this.#doc = null;
		this.#factories = null;
		this.#config = null;
		this.#applyingRemote = false;
		this.#baseline.reset();
		this.#join = createRoomJoinTracker();
		this.readOnly = false;
	}
}
