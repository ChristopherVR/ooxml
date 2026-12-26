import { NgStyle } from '@angular/common';
import {
	ChangeDetectionStrategy,
	Component,
	DestroyRef,
	ElementRef,
	computed,
	effect,
	inject,
	input,
	output,
	signal,
} from '@angular/core';
import { TranslatePipe } from '@ngx-translate/core';
import {
	presenterElapsed,
	presenterNextDisabled,
	presenterPaneAdvancesOnClick,
	presenterPrevDisabled,
	resolveShowSlideIndexes,
	visibleTemplateElements as filterVisibleTemplateElements,
} from 'ooxml-ui/pptx';
import type {
	AuthoredSlideRange,
	CanvasSize,
	PresentationSnapshot,
	ShowOrderCustomShow,
} from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';

import type { StyleMap } from './element-style';
import { followLiveShow } from './live-show';
import { PresentationInkMirrorComponent } from './presentation-ink-mirror.component';
import { PresentationSubtitleBarComponent } from './presentation-subtitle-bar.component';
import { PresenterControlsComponent } from './presenter-controls.component';
import { PresenterEndScreenComponent } from './presenter-end-screen.component';
import { PresenterNotesTextComponent } from './presenter-notes-text.component';
import {
	NOTES_FONT_SIZE_DEFAULT,
	NOTES_FONT_SIZE_MAX,
	NOTES_FONT_SIZE_MIN,
	NOTES_FONT_SIZE_STEP,
	clampNotesFontSize,
	currentSlideAt,
	elapsedSince,
	formatElapsed,
	formatTime,
	nextSlideAfter,
	presenterConsoleInk,
	presenterTimerProgress,
	resolvePresenterNotes,
	slideCounter,
	slideLabel,
} from './presenter-view-helpers';
import { PresenterWindowService } from './presenter-window.service';
import { SlideCanvasComponent } from './slide-canvas.component';

/** Clock tick interval (ms) for the current-time / elapsed display. */
const CLOCK_TICK_MS = 1000;

/**
 * PresenterViewComponent: the current slide (with ink), the next slide, notes,
 * clock, elapsed timer, font-size and navigation controls.
 *
 * Angular port of the React `PresenterView.tsx`. The orchestrator owns the
 * keyboard (no document keydown listener here). Previews reuse
 * `pptx-slide-canvas` with the master/layout elements prepended. Selector:
 * `pptx-presenter-view`.
 *
 * Inputs:
 *   - `slides`                (required): all slides in the deck
 *   - `currentSlideIndex`     (required): zero-based active slide index
 *   - `canvasSize`            (required): logical slide dimensions (px)
 *   - `templateElements`     : master/layout elements behind every slide
 *   - `mediaDataUrls`        : data-URL map for media assets
 *   - `presentationStartTime`: epoch ms when the presentation began, or null for the session timer
 *   - `isAudienceWindowOpen` : whether a separate audience window is open
 *
 * Outputs:
 *   - `movePresentationSlide`: emits +1 / -1 to step the active slide
 *   - `exit`                 : emits void to end the presentation
 *   - `openAudienceWindow`   : request opening the audience display window
 *   - `closeAudienceWindow`  : request closing the audience display window
 */
@Component({
	selector: 'pptx-presenter-view',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	imports: [
		NgStyle,
		SlideCanvasComponent,
		PresenterControlsComponent,
		PresenterEndScreenComponent,
		PresenterNotesTextComponent,
		PresentationInkMirrorComponent,
		PresentationSubtitleBarComponent,
		TranslatePipe,
	],
	styleUrl: './presenter-view.component.css',
	templateUrl: './presenter-view.component.html',
})
export class PresenterViewComponent {
	protected readonly presenterWindow = inject(PresenterWindowService);
	// Template-exposed constants.
	protected readonly NOTES_FONT_SIZE_MIN = NOTES_FONT_SIZE_MIN;
	protected readonly NOTES_FONT_SIZE_MAX = NOTES_FONT_SIZE_MAX;

	// ------------------------------------------------------------------
	// Inputs
	// ------------------------------------------------------------------

	readonly slides = input.required<PptxSlide[]>();
	readonly currentSlideIndex = input.required<number>();
	/**
	 * The running custom show, or null for the whole deck. The "next slide"
	 * preview MUST honour it: while a show is playing, the slide the next
	 * forward press lands on is the show's next member, not `index + 1`.
	 */
	readonly activeCustomShow = input<ShowOrderCustomShow | null>(null);
	/**
	 * The deck's authored `p:showPr/p:sldRg` slide-range restriction, or null
	 * for the whole deck. The next-slide preview must honour it the same way it
	 * honours {@link activeCustomShow}.
	 */
	readonly authoredRange = input<AuthoredSlideRange | null>(null);
	readonly canvasSize = input.required<CanvasSize>();
	readonly templateElements = input<readonly PptxElement[]>([]);
	readonly mediaDataUrls = input<Map<string, string>>(new Map());
	/**
	 * Epoch ms the show started, for a host that keeps its own time. Left out, the elapsed time
	 * is the presenter session's timer, which Pause and Reset drive.
	 */
	readonly presentationStartTime = input<number | null>(null);
	readonly isAudienceWindowOpen = input<boolean>(false);
	/** The show has run past its last slide. */
	readonly endOfShow = input<boolean>(false);
	/** Live captions, here and in the audience window. */
	readonly subtitlesVisible = input<boolean>(false);

	// ------------------------------------------------------------------
	// Outputs
	// ------------------------------------------------------------------

	readonly movePresentationSlide = output<1 | -1>();
	readonly exit = output<void>();
	readonly openAudienceWindow = output<void>();
	readonly closeAudienceWindow = output<void>();
	readonly navigateToSlide = output<number>();
	/** Captions was pressed: live captions on or off. */
	readonly subtitlesChange = output<boolean>();

	// ------------------------------------------------------------------
	// Internal state
	// ------------------------------------------------------------------

	/** Live wall-clock (epoch ms), advanced once per second. */
	private readonly now = signal(Date.now());

	/** Speaker-notes font size (px), clamped to the allowed range. */
	protected readonly notesFontSize = signal(NOTES_FONT_SIZE_DEFAULT);

	constructor() {
		// 1 Hz tick for the clock + elapsed timer + progress bar.
		if (typeof setInterval !== 'undefined') {
			const handle = setInterval(() => this.now.set(Date.now()), CLOCK_TICK_MS);
			inject(DestroyRef).onDestroy(() => clearInterval(handle));
		}
		effect((onCleanup) => {
			this.presenterWindow.updateSnapshot({
				subtitlesVisible: this.subtitlesVisible(),
				caption: '',
			});
			onCleanup(() => this.presenterWindow.updateSnapshot({ subtitlesVisible: false }));
		});
		const host = inject<ElementRef<HTMLElement>>(ElementRef);
		followLiveShow({
			stage: () => host.nativeElement,
			end: () => this.exit.emit(),
			slideId: () => (this.endOfShow() ? undefined : this.currentSlide()?.id),
			order: () =>
				resolveShowSlideIndexes(this.slides(), this.activeCustomShow(), this.authoredRange()),
		});
	}

	// ------------------------------------------------------------------
	// Derived signals
	// ------------------------------------------------------------------

	protected readonly currentSlide = computed<PptxSlide | undefined>(() =>
		currentSlideAt(this.slides(), this.currentSlideIndex()),
	);

	protected readonly nextSlide = computed<PptxSlide | undefined>(() =>
		nextSlideAfter(
			this.slides(),
			this.currentSlideIndex(),
			this.activeCustomShow(),
			this.authoredRange(),
		),
	);

	/** Current slide with master/layout elements prepended for preview. */
	protected readonly currentPreviewSlide = computed<PptxSlide | undefined>(() =>
		this.withTemplate(this.currentSlide()),
	);

	/** Next slide with master/layout elements prepended for preview. */
	protected readonly nextPreviewSlide = computed<PptxSlide | undefined>(() =>
		this.withTemplate(this.nextSlide()),
	);

	protected readonly notes = computed(() => resolvePresenterNotes(this.currentSlide()));

	protected readonly clockLabel = computed<string>(() => formatTime(new Date(this.now())));

	protected readonly elapsedMs = computed<number>(() =>
		this.presentationStartTime() === null
			? presenterElapsed(this.presenterWindow.timer(), this.now())
			: elapsedSince(this.presentationStartTime(), this.now()),
	);

	protected readonly elapsedLabel = computed<string>(() => formatElapsed(this.elapsedMs()));

	private readonly timerProgress = computed(() => presenterTimerProgress(this.elapsedMs()));

	/**
	 * Whether Previous / Next are unusable, straight from the shared rule.
	 *
	 * Next is NEVER disabled: PowerPoint's console advances from the last slide
	 * to the end-of-show screen and then out of the show, so gating it on
	 * `index >= slides.length - 1` (as this component used to) strands the
	 * presenter on the final slide with no way to finish, and the audience
	 * display never closes either.
	 */
	protected readonly prevDisabled = computed<boolean>(() =>
		presenterPrevDisabled(this.currentSlideIndex()),
	);

	protected readonly nextDisabled = computed<boolean>(() => presenterNextDisabled());

	/**
	 * The console zoom, applied to the current-slide pane.
	 *
	 * The pane used to hard-code `[zoom]="1"`, so the strip's zoom buttons
	 * mutated the snapshot (and the audience display honoured it) while the
	 * presenter's own pane never moved a pixel. Scaling the STAGE wrapper rather
	 * than the canvas mirrors React's `PresenterSlideFrame`: the canvas keeps
	 * auto-fitting its (layout-measured, transform-immune) viewport, and the
	 * zoom rides on top of that fit about the snapshot's focal point.
	 */
	protected readonly previewStageStyle = computed<StyleMap>(() => {
		const zoom = this.presenterWindow.snapshot().zoom;
		const originX = (zoom?.originX ?? 0.5) * 100;
		const originY = (zoom?.originY ?? 0.5) * 100;
		return {
			transform: `scale(${zoom?.scale ?? 1})`,
			'transform-origin': `${originX}% ${originY}%`,
		};
	});

	protected readonly timerPercent = computed<number>(() => this.timerProgress().percent);

	protected readonly progressValue = computed<number>(() =>
		Math.round(this.timerProgress().percent),
	);

	protected readonly slideBadge = computed<string>(() =>
		slideLabel(this.currentSlideIndex(), this.slides().length),
	);

	/**
	 * Clicking the current-slide pane advances the show, the way PowerPoint's
	 * presenter console does: it is how presenters actually drive a deck, with
	 * the Next button and the keyboard as fallbacks. A drawing tool owns the
	 * pointer instead, so clicking then annotates rather than jumping the deck
	 * out from under the stroke.
	 */
	protected readonly paneAdvancesOnClick = computed<boolean>(
		() =>
			!this.endOfShow() &&
			presenterPaneAdvancesOnClick(this.presenterWindow.snapshot().pointer?.tool),
	);

	protected onSlidePaneClick(): void {
		if (this.paneAdvancesOnClick()) {
			this.movePresentationSlide.emit(1);
		}
	}

	protected onControlsPatch(patch: Partial<PresentationSnapshot>): void {
		if (patch.subtitlesVisible === undefined) {
			this.presenterWindow.updateSnapshot(patch);
		} else {
			this.subtitlesChange.emit(patch.subtitlesVisible);
		}
	}

	/** The console's ink capture into the session snapshot (the audience mirrors it). */
	protected readonly ink = presenterConsoleInk(this.presenterWindow);

	protected readonly counterLabel = computed<string>(() =>
		slideCounter(this.currentSlideIndex(), this.slides().length),
	);

	protected readonly notesBodyStyle = computed<StyleMap>(() => ({
		'font-size': `${this.notesFontSize()}px`,
	}));

	// ------------------------------------------------------------------
	// Actions
	// ------------------------------------------------------------------

	protected increaseNotesFontSize(): void {
		this.notesFontSize.set(clampNotesFontSize(this.notesFontSize() + NOTES_FONT_SIZE_STEP));
	}

	protected decreaseNotesFontSize(): void {
		this.notesFontSize.set(clampNotesFontSize(this.notesFontSize() - NOTES_FONT_SIZE_STEP));
	}

	protected onToggleAudienceWindow(): void {
		if (this.isAudienceWindowOpen()) {
			this.closeAudienceWindow.emit();
		} else {
			this.openAudienceWindow.emit();
		}
	}

	/**
	 * Move the console onto the audience's screen and vice versa (PowerPoint's
	 * "Swap Displays"). Best-effort: the underlying Window Management API is not
	 * universally available, so a `false` result is not an error, it is a browser
	 * that will not move windows for us.
	 */
	protected onSwapDisplays(): void {
		void this.presenterWindow.swapDisplays();
	}

	// ------------------------------------------------------------------
	// Helpers
	// ------------------------------------------------------------------

	private withTemplate(slide: PptxSlide | undefined): PptxSlide | undefined {
		if (!slide) {
			return undefined;
		}
		const template = filterVisibleTemplateElements(slide, this.templateElements());
		if (template.length === 0) {
			return slide;
		}
		return { ...slide, elements: [...template, ...slide.elements] };
	}
}
