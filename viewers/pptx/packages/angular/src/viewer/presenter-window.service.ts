/**
 * presenter-window.service.ts: the presenter and audience windows for the
 * Angular binding, an adapter over the shared `createPresenterSessionController`
 * (the window, deck hand-over, BroadcastChannel protocol and Swap Displays),
 * which every binding uses, so a presenter from any framework drives an
 * audience tab rendered by any other.
 */

import { Injectable } from '@angular/core';
import {
	createPresenterSessionController,
	deferredPresenterSessionHostDeps,
	PRESENTATION_CHANNEL_NAME,
	PRESENTATION_MESSAGE_ORIGIN,
	PRESENTATION_NONCE_KEY,
} from 'ooxml-ui/pptx';
import type {
	LiveDocumentController,
	PptxPresenterSessionOptions,
	PresentationSnapshot,
	PresenterSessionController,
	PresenterSessionHandoffError,
	PresenterTimerState,
} from 'ooxml-ui/pptx';

import { controllerSignal } from './controller-signal';

export { parseAudienceNonce } from 'ooxml-ui/pptx';

/** BroadcastChannel name shared between presenter and audience tabs. */
export const PRESENTER_CHANNEL_NAME = PRESENTATION_CHANNEL_NAME;

/** Unique origin identifier so we only react to our own messages. */
export const PRESENTER_MSG_ORIGIN = PRESENTATION_MESSAGE_ORIGIN;

/** Hash key used to pass the session nonce to the audience tab. */
export const AUDIENCE_NONCE_KEY = PRESENTATION_NONCE_KEY;

export interface PresenterSlideChangeMessage {
	origin: typeof PRESENTER_MSG_ORIGIN;
	type: 'presenter-slide-change';
	slideIndex: number;
	sessionId: string;
}

export interface PresenterExitMessage {
	origin: typeof PRESENTER_MSG_ORIGIN;
	type: 'presenter-exit';
	sessionId: string;
}

export type PresenterMessage = PresenterSlideChangeMessage | PresenterExitMessage;

/** Type guard for messages arriving on the presenter BroadcastChannel. */
export function isPresenterMessage(data: unknown): data is PresenterMessage {
	if (typeof data !== 'object' || data === null) {
		return false;
	}
	const msg = data as Record<string, unknown>;
	return (
		msg.origin === PRESENTER_MSG_ORIGIN &&
		typeof msg.sessionId === 'string' &&
		(msg.type === 'presenter-slide-change' || msg.type === 'presenter-exit')
	);
}

@Injectable({ providedIn: 'root' })
export class PresenterWindowService {
	private content: ArrayBuffer | Uint8Array | null = null;
	private onSlide: (index: number) => void = () => undefined;
	private onExit: () => void = () => undefined;
	private hostOptions: () => PptxPresenterSessionOptions | undefined = () => undefined;
	private reportHandoff: (error: PresenterSessionHandoffError) => void = (error) =>
		console.error(error);
	private decks: ReturnType<LiveDocumentController['sessionDecks']> | undefined;
	private readonly session: PresenterSessionController = createPresenterSessionController({
		// The viewer's `presenterSession` input is read when each hook runs: this service is
		// created before the component's inputs are set.
		...deferredPresenterSessionHostDeps(() => this.hostOptions()),
		onHandoffError: (error) => this.reportHandoff(error),
		getSource: () => this.content,
		getCurrentDeck: async () => (await this.decks?.getCurrentDeck?.()) ?? null,
		prepareAudienceDeck: (sessionId) =>
			this.decks?.prepareAudienceDeck?.(sessionId) ??
			Promise.reject(new Error('No presentation is open')),
		onAudienceSlide: (index) => this.onSlide(index),
		onAudienceExit: () => this.onExit(),
	});
	private readonly state = controllerSignal(this.session);

	/**
	 * Bind the viewer's `presenterSession` input (the host's own hand-off for the audience
	 * window), the report for a failed hand-off and `live`, whose deck as it is open now goes to
	 * the audience in place of the opened file. Called once from the component.
	 */
	bindHost(
		options: () => PptxPresenterSessionOptions | undefined,
		onHandoffError: (error: PresenterSessionHandoffError) => void,
		live?: LiveDocumentController,
	): void {
		this.decks = live?.sessionDecks(options);
		this.hostOptions = options;
		this.reportHandoff = onHandoffError;
	}

	/** The snapshot both windows share (reactive). */
	snapshot(): PresentationSnapshot {
		return this.state().snapshot;
	}

	/** The console's elapsed-time timer, which Pause and Reset drive (reactive). */
	timer(): PresenterTimerState {
		return this.state().timer;
	}

	/** A show begins: its elapsed time restarts from zero, running. */
	startTimer(): void {
		this.session.startTimer();
	}

	/** Whether the audience window is open (reactive). */
	isAudienceWindowOpen(): boolean {
		return this.state().audienceOpen;
	}

	/** PowerPoint's "Swap Displays". False with no audience window or no Window Management API. */
	swapDisplays(): Promise<boolean> {
		return this.session.swapDisplays();
	}

	syncSlideToAudience(slideIndex: number): void {
		this.updateSnapshot({ slideIndex });
	}

	updateSnapshot(patch: Partial<PresentationSnapshot>): void {
		this.session.updateSnapshot(patch);
	}

	/** The slides are about to change during the show: the audience window is told. */
	deckChanged(...change: Parameters<PresenterSessionController['deckChanged']>): void {
		this.session.deckChanged(...change);
	}

	closeAudienceWindow(): void {
		this.session.closeAudience();
	}

	/** Open the audience tab and hand it `content`. False when the popup is blocked. */
	openAudienceWindow(content: ArrayBuffer | Uint8Array | null, currentSlideIndex: number): boolean {
		this.content = content;
		this.session.updateSnapshot({ slideIndex: currentSlideIndex });
		return this.session.openAudience();
	}

	/** Connect an audience tab to the presenter channel and announce readiness. */
	connectAudience(onSlide: (index: number) => void, onExit: () => void): () => void {
		if (this.session.getSnapshot().role !== 'audience') {
			return () => undefined;
		}
		this.onSlide = onSlide;
		this.onExit = onExit;
		this.session.connect();
		return () => this.session.dispose();
	}
}
