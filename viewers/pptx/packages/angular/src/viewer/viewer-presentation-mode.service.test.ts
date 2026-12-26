/**
 * viewer-presentation-mode.service.test.ts: which slide a show opens on
 * (issue: wave-4 B1, "the show opens on a slide the show includes").
 *
 * Every way of entering the show funnels through
 * `ViewerPresentationModeService.present()` / `.presentFromBeginning()`, which
 * in turn read `ViewerCustomShowsService.showEntryIndex()` /
 * `.showFirstIndex()` (covered in depth by `custom-shows-deck.test.ts`). This
 * file pins the SERVICE-LEVEL wiring: `present()` opens on the active slide
 * when the show includes it (or the closest show slide onward), and
 * `presentFromBeginning()` always opens the show's own first slide, using the
 * authored `p:showPr/p:sldRg` range the host hands it through `bind()`.
 */
import { Injector, runInInjectionContext, signal } from '@angular/core';
import type { StaticProvider } from '@angular/core';
import { presenterElapsed, resolveCustomization } from 'ooxml-ui/pptx';
import type { AuthoredSlideRange } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { LoadContentService } from './load-content.service';
import { PresenterWindowService } from './presenter-window.service';
import { ViewerCustomShowsService } from './viewer-custom-shows.service';
import { ViewerCustomizationService } from './viewer-customization.service';
import { ViewerPresentationModeService } from './viewer-presentation-mode.service';

function slide(n: number): PptxSlide {
	return {
		id: `ppt/slides/slide${n}.xml`,
		rId: `rId${n + 1}`,
		slideNumber: n,
		elements: [],
	} as PptxSlide;
}

const DECK: PptxSlide[] = [slide(1), slide(2), slide(3), slide(4)];

/** A minimal host: tracks the active slide index the service sets. */
function harness(
	initialActiveIndex: number,
	authoredRange: AuthoredSlideRange | null,
	providers: StaticProvider[] = [],
): {
	loader: LoadContentService;
	presentationMode: ViewerPresentationModeService;
	activeSlideIndex: () => number;
	presenterWindow: PresenterWindowService;
} {
	const injector = Injector.create({
		providers: [
			{ provide: LoadContentService, useClass: LoadContentService },
			{ provide: PresenterWindowService, useClass: PresenterWindowService },
			{ provide: ViewerCustomShowsService, useClass: ViewerCustomShowsService },
			{ provide: ViewerPresentationModeService, useClass: ViewerPresentationModeService },
			...providers,
		],
	});
	const loader = runInInjectionContext(injector, () => injector.get(LoadContentService));
	const customShows = runInInjectionContext(injector, () => injector.get(ViewerCustomShowsService));
	const presentationMode = runInInjectionContext(injector, () =>
		injector.get(ViewerPresentationModeService),
	);

	let activeIndex = initialActiveIndex;
	customShows.bind({ activeSlideIndex: () => activeIndex, liveSlides: () => DECK });
	presentationMode.bind({
		slideCount: () => loader.slides().length || DECK.length,
		activeSlideIndex: () => activeIndex,
		setActiveSlideIndex: (index) => {
			activeIndex = index;
		},
		clearEditing: () => undefined,
		clearSelection: () => undefined,
		sourceContent: () => null,
		canEdit: () => true,
		authoredRange: () => authoredRange,
		promptKeepAnnotations: () => undefined,
		applyRehearsalTimings: () => undefined,
	});
	loader.slides.set(DECK);

	return {
		loader,
		presentationMode,
		activeSlideIndex: () => activeIndex,
		presenterWindow: injector.get(PresenterWindowService),
	};
}

describe('viewerPresentationModeService entry index (no custom show)', () => {
	it('present() keeps the active slide when the authored range includes it', () => {
		const { presentationMode, activeSlideIndex } = harness(2, { fromIndex: 1, toIndex: 3 });
		presentationMode.present();
		expect(activeSlideIndex()).toBe(2);
	});

	it('present() jumps to the range start when the active slide is outside the authored range', () => {
		const { presentationMode, activeSlideIndex } = harness(0, { fromIndex: 1, toIndex: 2 });
		presentationMode.present();
		expect(activeSlideIndex()).toBe(1);
	});

	it("presentFromBeginning() always opens the range's own first slide", () => {
		const { presentationMode, activeSlideIndex } = harness(3, { fromIndex: 1, toIndex: 2 });
		presentationMode.presentFromBeginning();
		expect(activeSlideIndex()).toBe(1);
	});

	it('presentFromBeginning() opens deck index 0 with no authored range', () => {
		const { presentationMode, activeSlideIndex } = harness(2, null);
		presentationMode.presentFromBeginning();
		expect(activeSlideIndex()).toBe(0);
	});

	it('present() flips presenting on', () => {
		const { presentationMode } = harness(0, null);
		expect(presentationMode.presenting()).toBeFalsy();
		presentationMode.present();
		expect(presentationMode.presenting()).toBeTruthy();
	});
});

describe('viewerPresentationModeService in Presenter View', () => {
	it('steps in the order of the show and ends with Escape', () => {
		const { presentationMode, activeSlideIndex } = harness(0, { fromIndex: 1, toIndex: 2 });
		presentationMode.presentPresenter();
		presentationMode.movePresenter(1);
		presentationMode.movePresenter(1);
		expect(activeSlideIndex()).toBe(2);
		presentationMode.handlePresenterKey(new KeyboardEvent('keydown', { key: 'ArrowLeft' }));
		expect(activeSlideIndex()).toBe(1);
		presentationMode.handlePresenterKey(new KeyboardEvent('keydown', { key: 'Escape' }));
		expect(presentationMode.presentingPresenter()).toBe(false);
	});

	it('shows the end of the show after the last slide, and Next ends the show from there', () => {
		const { presentationMode, activeSlideIndex } = harness(0, { fromIndex: 1, toIndex: 2 });
		presentationMode.presentPresenter();
		presentationMode.movePresenterTo(2);
		expect(presentationMode.presenterAtEnd()).toBe(false);
		presentationMode.movePresenter(1);
		expect(presentationMode.presenterAtEnd()).toBe(true);
		expect(activeSlideIndex()).toBe(2);
		presentationMode.movePresenter(-1);
		expect(presentationMode.presenterAtEnd()).toBe(false);
		expect(activeSlideIndex()).toBe(2);
		presentationMode.movePresenter(1);
		presentationMode.movePresenter(1);
		expect(presentationMode.presenterAtEnd()).toBe(false);
		expect(presentationMode.presentingPresenter()).toBe(false);
	});

	it('starts over instead in a show that repeats', () => {
		const { presentationMode, activeSlideIndex, loader } = harness(0, null);
		loader.presentationProperties.set({ loopContinuously: true });
		presentationMode.presentPresenter();
		presentationMode.movePresenterTo(DECK.length - 1);
		presentationMode.movePresenter(1);
		expect(activeSlideIndex()).toBe(0);
		expect(presentationMode.presenterAtEnd()).toBe(false);
	});
});

describe('viewerPresentationModeService presenter timer', () => {
	afterEach(() => {
		vi.useRealTimers();
	});

	it('starts with the show, survives the console swap and pauses', () => {
		vi.useFakeTimers({ now: 10_000 });
		const { presentationMode, presenterWindow } = harness(0, null);
		const elapsed = () => presenterElapsed(presenterWindow.timer());
		vi.advanceTimersByTime(60_000);
		presentationMode.present();
		vi.advanceTimersByTime(3_000);
		presentationMode.togglePresenterView();
		expect(elapsed()).toBe(3_000);
		presenterWindow.updateSnapshot({ paused: true });
		vi.advanceTimersByTime(5_000);
		expect(elapsed()).toBe(3_000);

		presentationMode.exitPresenter();
		presentationMode.presentPresenter();
		vi.advanceTimersByTime(1_000);
		expect(elapsed()).toBe(1_000);
		expect(presenterWindow.snapshot().paused).toBeFalsy();
	});
});

describe('viewerPresentationModeService live captions', () => {
	it('switches the setting Set Up Slide Show shows', () => {
		const { presentationMode, loader } = harness(0, null);
		presentationMode.toggleSubtitles();
		expect(loader.presentationProperties().showSubtitles).toBeTruthy();
		expect(presentationMode.subtitlesVisible()).toBeTruthy();
		loader.presentationProperties.update((properties) => ({ ...properties, showSubtitles: false }));
		expect(presentationMode.subtitlesVisible()).toBeFalsy();
	});

	it('stays off when the host turned captions off', () => {
		const resolved = signal(resolveCustomization({ captions: { enabled: false } }));
		const { presentationMode, loader } = harness(0, null, [
			{ provide: ViewerCustomizationService, useValue: { resolved } },
		]);
		presentationMode.toggleSubtitles();
		expect(loader.presentationProperties().showSubtitles).toBeFalsy();
		loader.presentationProperties.set({ showSubtitles: true });
		expect(presentationMode.subtitlesVisible()).toBeFalsy();
	});
});
