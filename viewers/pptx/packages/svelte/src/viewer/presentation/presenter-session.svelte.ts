import {
	createPresenterSessionController,
	deferredPresenterSessionHostDeps,
	deferredSessionDecks,
} from 'ooxml-ui/pptx';
import type {
	LiveDocumentController,
	PptxPresenterSessionOptions,
	PresentationSnapshot,
	PresenterSessionHandoffError,
	PresenterSessionController,
	PresenterSessionState,
	PresenterTimerState,
} from 'ooxml-ui/pptx';

import { controllerState } from '../state/controller-state';
import type { ControllerState } from '../state/controller-state';

export interface PresenterSessionOptions {
	getSource: () => Uint8Array | ArrayBuffer | null | undefined;
	/** The deck as it is open now, which the audience gets instead of `getSource`. */
	getDecks?: () => ReturnType<LiveDocumentController['sessionDecks']> | undefined;
	onAudienceSlide: (index: number) => void;
	onAudienceExit: () => void;
	/** The host `presenterSession` prop, read when each hook runs (props stay reactive). */
	getPresenterSession?: () => PptxPresenterSessionOptions | undefined;
	/** The deck could not be handed to the audience window, which was closed. */
	onHandoffError?: (error: PresenterSessionHandoffError) => void;
}

/**
 * The presenter and audience windows for the Svelte binding: the shared
 * `createPresenterSessionController` read through the store adapter.
 */
export class PresenterSession {
	readonly controller: PresenterSessionController;
	readonly #state: ControllerState<PresenterSessionState>;
	readonly isAudience: boolean;

	constructor(options: PresenterSessionOptions) {
		const getPresenterSession = options.getPresenterSession;
		this.controller = createPresenterSessionController({
			...(getPresenterSession ? deferredPresenterSessionHostDeps(getPresenterSession) : {}),
			...(options.onHandoffError ? { onHandoffError: options.onHandoffError } : {}),
			getSource: options.getSource,
			...(options.getDecks ? deferredSessionDecks(options.getDecks) : {}),
			onAudienceSlide: options.onAudienceSlide,
			onAudienceExit: options.onAudienceExit,
		});
		this.#state = controllerState(this.controller);
		this.isAudience = this.controller.getSnapshot().role === 'audience';
	}

	get audienceOpen(): boolean {
		return this.#state.current.audienceOpen;
	}
	get snapshot(): PresentationSnapshot {
		return this.#state.current.snapshot;
	}
	/** The console's elapsed-time timer, which Pause and Reset drive. */
	get timer(): PresenterTimerState {
		return this.#state.current.timer;
	}
	/** A show begins: its elapsed time restarts from zero, running. */
	startTimer(): void {
		if (!this.isAudience) {
			this.controller.startTimer();
		}
	}
	connect(): void {
		this.controller.connect();
	}
	openAudience(): boolean {
		return this.controller.openAudience();
	}
	swapDisplays(): Promise<boolean> {
		return this.controller.swapDisplays();
	}
	/** The presenter moved to `slideIndex`. */
	sync(slideIndex: number): void {
		if (!this.isAudience) {
			this.controller.updateSnapshot({ slideIndex });
		}
	}
	updateSnapshot(patch: Partial<PresentationSnapshot>): void {
		this.controller.updateSnapshot(patch);
	}
	closeAudience(): void {
		this.controller.closeAudience();
	}
	dispose(): void {
		this.controller.dispose();
	}
}
