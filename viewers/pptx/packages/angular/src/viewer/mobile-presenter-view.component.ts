import { NgStyle } from '@angular/common';
import {
	ChangeDetectionStrategy,
	Component,
	CUSTOM_ELEMENTS_SCHEMA,
	DestroyRef,
	ElementRef,
	computed,
	effect,
	inject,
	input,
	output,
	signal,
	untracked,
	viewChild,
} from '@angular/core';
import type { WritableSignal } from '@angular/core';
import { TranslatePipe, TranslateService } from '@ngx-translate/core';
import type {
	AuthoredSlideRange,
	CanvasSize,
	PresenterConsoleRequestEvent,
	PresenterConsoleViewState,
	ShowOrderCustomShow,
	ViewportClientSize,
} from 'ooxml-ui/pptx';
import {
	formatMobileElapsed,
	mobileElapsedSince,
	mobileNextThumbSize,
	mobilePresenterInkRequest,
	mobilePresenterInkViewState,
	mobilePresenterLayout,
	mobileSlideCounter,
	observeViewportClientSize,
	presenterElapsed,
	presenterNextDisabled,
	presenterPrevDisabled,
	resolveShowSlideIndexes,
	visibleTemplateElements as filterVisibleTemplateElements,
} from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';

import { followLiveShow } from './live-show';
import { PresentationInkMirrorComponent } from './presentation-ink-mirror.component';
import { PresenterEndScreenComponent } from './presenter-end-screen.component';
import { PresenterNotesTextComponent } from './presenter-notes-text.component';
import {
	currentSlideAt,
	nextSlideAfter,
	presenterConsoleInk,
	resolvePresenterNotes,
} from './presenter-view-helpers';
import { PresenterWindowService } from './presenter-window.service';
import { SlideCanvasComponent } from './slide-canvas.component';
import { translationsSignal } from './translations-signal';

/** Clock tick interval (ms) for the elapsed-timer display. */
const CLOCK_TICK_MS = 1000;

/**
 * MobilePresenterViewComponent: single-column phone layout for presenter /
 * speaker view, shown instead of the desktop split-screen
 * `PresenterViewComponent` when the speaker enters presenter mode on a small
 * screen (the orchestrator branches on `IsMobileService.isMobile()`). The
 * desktop layout is left unchanged; only the layout differs.
 *
 * Top to bottom: header (elapsed timer + slide counter + exit), the current
 * slide large, a small next-slide thumbnail, scrollable speaker notes, and
 * prev/next controls; all offset by the device safe-area insets. In landscape
 * the slide sits on the left and the rest on the right (shared
 * `mobilePresenterLayout`), and the slide always fits its measured pane with
 * the deck's aspect ratio. Pure geometry
 * / labels / time formatting come from `pptx-viewer-shared` (`presenter-mobile`,
 * re-exported via `../internal/shared`). Slide rendering reuses
 * `pptx-slide-canvas` like the desktop presenter.
 *
 * The desktop strip's ink tools (laser, pen, highlighter, eraser) sit above the
 * slide, and the slide draws with the armed one into the presenter session
 * snapshot through the shared `createPresenterInkInput` (`presenterConsoleInk`,
 * as the desktop console does), so the audience display mirrors the phone.
 *
 * Selector: `pptx-mobile-presenter-view`. Keyboard navigation is owned by the
 * orchestrator; this component registers no document keydown listener.
 */
@Component({
	selector: 'pptx-mobile-presenter-view',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	schemas: [CUSTOM_ELEMENTS_SCHEMA],
	host: {
		'[style]': 'layout().root',
		'[attr.data-pptx-mpresenter-orientation]': 'layout().orientation',
	},
	imports: [
		NgStyle,
		PresenterEndScreenComponent,
		PresenterNotesTextComponent,
		SlideCanvasComponent,
		PresentationInkMirrorComponent,
		TranslatePipe,
	],
	styleUrl: './mobile-presenter-view.component.css',
	templateUrl: './mobile-presenter-view.component.html',
})
export class MobilePresenterViewComponent {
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

	// ------------------------------------------------------------------
	// Outputs
	// ------------------------------------------------------------------

	/** The show has run past its last slide. */
	readonly endOfShow = input<boolean>(false);
	readonly movePresentationSlide = output<1 | -1>();
	readonly exit = output<void>();

	// ------------------------------------------------------------------
	// Internal state
	// ------------------------------------------------------------------

	/** Live wall-clock (epoch ms), advanced once per second. */
	private readonly now = signal(Date.now());

	/** The presenter session both windows share (armed tool, ink, laser). */
	protected readonly presenterWindow = inject(PresenterWindowService);
	private readonly translate = inject(TranslateService);
	private readonly translations = translationsSignal(this.translate);

	/** The slide's ink capture into the session snapshot (the audience mirrors it). */
	protected readonly ink = presenterConsoleInk(this.presenterWindow);

	/** The desktop strip, limited to its ink tools; pressed = the armed tool. */
	protected readonly inkTools = computed<PresenterConsoleViewState>(() => {
		this.translations();
		return {
			...mobilePresenterInkViewState(this.presenterWindow.snapshot()),
			translate: (key, params) => this.translate.instant(key, params),
		};
	});

	/** A press on an ink tool arms it, or puts the armed one down. */
	protected onInkTool(event: Event): void {
		const patch = mobilePresenterInkRequest(
			(event as PresenterConsoleRequestEvent).detail.id,
			this.presenterWindow.snapshot(),
		);
		if (patch) {
			this.presenterWindow.updateSnapshot(patch);
		}
	}

	// ------------------------------------------------------------------
	// Layout: the slide fits the measured pane with the deck's aspect (width
	// in portrait, width and height in landscape, beside the notes).
	// ------------------------------------------------------------------

	private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);
	private readonly mainRef = viewChild<ElementRef<HTMLElement>>('main');
	/** The console's client size (the orientation follows it). */
	protected readonly hostSize = signal<ViewportClientSize>({ width: 0, height: 0 });
	/** The slide pane's client size, padding included. */
	protected readonly paneSize = signal<ViewportClientSize>({ width: 0, height: 0 });

	protected readonly layout = computed(() =>
		mobilePresenterLayout(this.canvasSize(), this.hostSize(), this.paneSize()),
	);

	/** The capture box is the fitted slide itself, so ink points are fractions of it. */
	protected readonly slideBoxStyle = computed(() => {
		const { width, height } = this.layout().slide;
		return { width: `${width}px`, height: `${height}px` };
	});

	constructor() {
		if (typeof setInterval !== 'undefined') {
			const handle = setInterval(() => this.now.set(Date.now()), CLOCK_TICK_MS);
			inject(DestroyRef).onDestroy(() => clearInterval(handle));
		}
		followLiveShow({
			stage: () => this.host.nativeElement,
			end: () => this.exit.emit(),
			slideId: () => (this.endOfShow() ? undefined : this.currentSlide()?.id),
			order: () =>
				resolveShowSlideIndexes(this.slides(), this.activeCustomShow(), this.authoredRange()),
		});
		this.observeSize(() => this.host.nativeElement, this.hostSize);
		this.observeSize(() => this.mainRef()?.nativeElement, this.paneSize);
	}

	/** Track an element's client size into `size` while it is rendered. */
	private observeSize(
		element: () => HTMLElement | undefined,
		size: WritableSignal<ViewportClientSize>,
	): void {
		effect((onCleanup) => {
			const node = element();
			if (!node || typeof node.getBoundingClientRect !== 'function') {
				return;
			}
			untracked(() => onCleanup(observeViewportClientSize(node, (next) => size.set(next))));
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

	protected readonly currentPreviewSlide = computed<PptxSlide | undefined>(() =>
		this.withTemplate(this.currentSlide()),
	);

	protected readonly nextPreviewSlide = computed<PptxSlide | undefined>(() =>
		this.withTemplate(this.nextSlide()),
	);

	protected readonly notes = computed(() => resolvePresenterNotes(this.currentSlide()));

	protected readonly elapsedLabel = computed<string>(() =>
		formatMobileElapsed(
			this.presentationStartTime() === null
				? presenterElapsed(this.presenterWindow.timer(), this.now())
				: mobileElapsedSince(this.presentationStartTime(), this.now()),
		),
	);

	protected readonly counterLabel = computed<string>(() =>
		mobileSlideCounter(this.currentSlideIndex(), this.slides().length),
	);

	// The desktop console's rules, not a phone-sized copy of them: Next stays live
	// on the last slide so the presenter can reach the end-of-show screen and
	// finish, exactly as the split-screen console does.
	protected readonly prevDisabled = computed<boolean>(() =>
		presenterPrevDisabled(this.currentSlideIndex()),
	);

	protected readonly nextDisabled = computed<boolean>(() => presenterNextDisabled());

	/** Next-slide thumbnail box (CSS px); width drives the slide-canvas autoFit. */
	protected readonly thumbStyle = computed(() => {
		const size = this.canvasSize();
		const thumb = mobileNextThumbSize(size.width, size.height);
		return { width: `${thumb.width}px`, height: `${thumb.height}px` };
	});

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
