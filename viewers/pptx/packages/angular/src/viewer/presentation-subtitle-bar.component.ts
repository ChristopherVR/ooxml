/**
 * presentation-subtitle-bar.component.ts: Live caption/subtitle bar for
 * presentation mode, driven by the Web Speech API when available.
 *
 * Ported from React:
 *   packages/react/src/viewer/components/PresentationSubtitleBar.tsx
 *
 * Selector: `pptx-presentation-subtitle-bar`
 *
 * Inputs:
 *   - `visible` (required): show/hide the bar and start/stop recognition.
 *
 * When `visible` is false the component renders nothing and stops the
 * recognition session. When the Web Speech API is unavailable the bar still
 * renders but shows a "not supported" message.
 *
 * All speech-API access is isolated behind `_getSpeechCtor()`. Caption text accumulation
 * and the recogniser's life live in the shared {@link listenForCaptions}.
 */

import {
	ChangeDetectionStrategy,
	Component,
	computed,
	DestroyRef,
	OnChanges,
	SimpleChanges,
	inject,
	input,
	output,
	signal,
} from '@angular/core';
import { translate } from '@ngx-translate/core';
import {
	captionBarPlacement,
	listenForCaptions,
	subtitleRecognitionLanguage,
	subtitleSettingsFromOptions,
} from 'ooxml-ui/pptx';

import { captionDisplayText, getSpeechRecognitionCtor } from './presentation-subtitle-helpers';
import type { SpeechSupportState } from './presentation-subtitle-helpers';
import { ViewerOptionsService } from './viewer-options.service';

@Component({
	selector: 'pptx-presentation-subtitle-bar',
	standalone: true,
	host: { '[style]': 'placement()' },
	changeDetection: ChangeDetectionStrategy.OnPush,
	styles: `
		:host {
			display: block;
			position: absolute;
			transform: translateX(-50%);
			z-index: 70;
			min-width: 300px;
			pointer-events: none;
		}

		.pptx-ng-subtitle-inner {
			padding: 0.75rem 1.5rem;
			border-radius: 0.5rem;
			background: rgba(0, 0, 0, 0.75);
			border: 1px solid rgba(255, 255, 255, 0.1);
			/* Very light blur, safe to omit if the browser doesn't support it. */
			backdrop-filter: blur(4px);
		}

		.pptx-ng-subtitle-text {
			display: block;
			text-align: center;
			font-size: 0.9375rem; /* 15 px */
			line-height: 1.5;
			color: rgba(255, 255, 255, 0.7);
			font-style: italic;
			font-family: system-ui, sans-serif;
			white-space: pre-wrap;
			word-break: break-word;
		}
	`,
	template: `
		@if (visible()) {
			<div class="pptx-ng-subtitle-inner">
				<span class="pptx-ng-subtitle-text">{{ displayText() }}</span>
			</div>
		}
	`,
})
export class PresentationSubtitleBarComponent implements OnChanges {
	// ------------------------------------------------------------------
	// Inputs
	// ------------------------------------------------------------------

	/** Show the subtitle bar and start speech recognition when true. */
	readonly visible = input.required<boolean>();

	/** Leaves the notes of Presenter View free. */
	readonly isPresenterView = input(false);
	protected readonly placement = computed(() => captionBarPlacement(this.isPresenterView()));

	/** What was recognized, whenever it changes. */
	readonly caption = output<string>();

	// ------------------------------------------------------------------
	// Internal signals
	// ------------------------------------------------------------------

	private readonly _captionText = signal<string>('');
	private readonly _supportState = signal<SpeechSupportState>('unknown');

	/** Reactive translated caption strings (used inside the recognition wiring). */
	private readonly listeningLabel = translate('pptx.subtitles.listening');
	private readonly notSupportedLabel = translate('pptx.subtitles.notSupported');
	private readonly blockedLabel = translate('pptx.record.microphoneFailed');

	/** The text string rendered in the caption bar. */
	protected readonly displayText = signal<string>(this.listeningLabel());

	// ------------------------------------------------------------------
	// Recognition lifecycle bookkeeping
	// ------------------------------------------------------------------

	/** Ends the listening that runs, if any. */
	private _stopListening: (() => void) | undefined;

	private readonly _destroyRef = inject(DestroyRef);
	private readonly options = inject(ViewerOptionsService, { optional: true });

	constructor() {
		this._destroyRef.onDestroy(() => {
			this._stopRecognition();
		});
	}

	// ------------------------------------------------------------------
	// Lifecycle
	// ------------------------------------------------------------------

	ngOnChanges(changes: SimpleChanges): void {
		if (!('visible' in changes)) {
			return;
		}
		if (this.visible()) {
			this._startRecognition();
		} else {
			this._stopRecognition();
		}
	}

	// ------------------------------------------------------------------
	// Speech recognition management
	// ------------------------------------------------------------------

	private _startRecognition(): void {
		this._stopListening?.();
		this._captionText.set('');
		this._supportState.set('supported');
		this._stopListening = listenForCaptions({
			language: subtitleRecognitionLanguage(
				subtitleSettingsFromOptions(this.options?.options()),
				typeof navigator === 'undefined' ? 'en-US' : navigator.language,
			),
			onCaption: (caption) => {
				this._captionText.set(caption);
				this.caption.emit(caption);
				this._updateDisplayText();
			},
			onFailure: (state) => {
				this._supportState.set(state);
				this._updateDisplayText();
			},
			Recognition: this._getSpeechCtor(),
		});
		this._updateDisplayText();
	}

	private _stopRecognition(): void {
		this._stopListening?.();
		this._stopListening = undefined;
		this._captionText.set('');
		this._updateDisplayText();
	}

	/**
	 * Thin wrapper around {@link getSpeechRecognitionCtor} so tests can spy on
	 * or override this method without patching `globalThis`.
	 */
	protected _getSpeechCtor() {
		return getSpeechRecognitionCtor();
	}

	// ------------------------------------------------------------------
	// Display text derivation
	// ------------------------------------------------------------------

	private _updateDisplayText(): void {
		const text = captionDisplayText(
			this._supportState(),
			this._captionText(),
			this.notSupportedLabel(),
			this.listeningLabel(),
			this.blockedLabel(),
		);
		this.displayText.set(text);
	}
}
