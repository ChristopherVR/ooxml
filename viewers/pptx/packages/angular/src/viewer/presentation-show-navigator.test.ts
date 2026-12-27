import { pendingSlide } from 'ooxml-ui/pptx';
import type { AuthoredSlideRange } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import type { AnimationPlaybackService } from './animation-playback.service';
import type { PresentationAnnotationsService } from './presentation-annotations.service';
import { PresentationShowNavigator } from './presentation-show-navigator';

/**
 * The show navigator's slide-selection rules, driven directly (no TestBed): the
 * class is a plain signal holder, so its dependencies are trivially faked.
 */

function slides(...hidden: boolean[]): PptxSlide[] {
	return hidden.map(
		(isHidden, index) =>
			({
				id: `s${index + 1}`,
				rId: `rId${index + 1}`,
				slideNumber: index + 1,
				elements: [],
				hidden: isHidden,
			}) as PptxSlide,
	);
}

interface Harness {
	navigator: PresentationShowNavigator;
	emitted: number[];
	closes: number;
}

function makeNavigator(
	deck: PptxSlide[],
	endWithBlackSlide?: boolean,
	options?: {
		loopContinuously?: boolean;
		authoredRange?: AuthoredSlideRange;
		setActiveSlide?: (index: number) => void;
		advanceBuild?: () => boolean;
	},
): Harness {
	const emitted: number[] = [];
	let closes = 0;
	// Only the members the navigator actually touches are implemented.
	const playback = {
		advance: options?.advanceBuild ?? (() => false),
		isSeededCompleted: () => false,
		setSlide: () => undefined,
	} as unknown as AnimationPlaybackService;
	const annotations = {
		setActiveSlide: options?.setActiveSlide ?? (() => undefined),
	} as unknown as PresentationAnnotationsService;

	const navigator = new PresentationShowNavigator({
		slides: () => deck,
		currentSlide: () => deck[navigator.currentIndex()],
		showWithAnimation: () => true,
		playback,
		annotations,
		emitIndex: (index) => emitted.push(index),
		requestClose: () => {
			closes += 1;
		},
		...(endWithBlackSlide === undefined ? {} : { endWithBlackSlide: () => endWithBlackSlide }),
		...(options?.loopContinuously === undefined
			? {}
			: { loopContinuously: () => options.loopContinuously }),
		...(options?.authoredRange === undefined ? {} : { authoredRange: () => options.authoredRange }),
	});
	return {
		navigator,
		emitted,
		get closes() {
			return closes;
		},
	};
}

describe('presentationShowNavigator hidden slides', () => {
	it('skips a hidden slide advancing forward', () => {
		const { navigator } = makeNavigator(slides(false, true, false));
		navigator.navigate('next');
		expect(navigator.currentIndex()).toBe(2);
	});

	it('skips a hidden slide going backward', () => {
		const { navigator } = makeNavigator(slides(false, true, false));
		navigator.goToSlide(2);
		navigator.navigate('prev');
		expect(navigator.currentIndex()).toBe(0);
	});

	it('does not seed the next entry as built when a back press at the start goes nowhere', () => {
		const { navigator } = makeNavigator(slides(false, false));
		navigator.navigate('prev');
		expect(navigator.takePendingCompletedEntry()).toBeFalsy();
	});

	it('stays on the first show slide on a backward press', () => {
		const { navigator } = makeNavigator(slides(false, false));
		navigator.navigate('prev');
		expect(navigator.currentIndex()).toBe(0);
	});

	it('ends the show at the last VISIBLE slide when trailing slides are hidden', () => {
		const { navigator } = makeNavigator(slides(false, false, true, true));
		navigator.goToSlide(1);
		navigator.navigate('next');
		expect(navigator.currentIndex()).toBe(1);
		expect(navigator.endOfShow()).toBeTruthy();
	});

	it('lands Home / End on the first / last VISIBLE slide', () => {
		const { navigator } = makeNavigator(slides(true, false, false, true));
		navigator.navigate('last');
		expect(navigator.currentIndex()).toBe(2);
		navigator.navigate('first');
		expect(navigator.currentIndex()).toBe(1);
	});

	it('still reaches a hidden slide by direct jump (typed slide number)', () => {
		const { navigator, emitted } = makeNavigator(slides(false, true, false));
		navigator.goToSlide(1);
		expect(navigator.currentIndex()).toBe(1);
		expect(emitted).toStrictEqual([1]);
	});

	it('escapes forward from a hidden slide reached by number', () => {
		const { navigator } = makeNavigator(slides(false, true, false));
		navigator.goToSlide(1);
		navigator.navigate('next');
		expect(navigator.currentIndex()).toBe(2);
	});

	it('presents every slide when the whole deck is hidden', () => {
		// Deliberate: a show that opens on an inert black screen reads as broken.
		const { navigator } = makeNavigator(slides(true, true));
		navigator.navigate('next');
		expect(navigator.currentIndex()).toBe(1);
	});
});

describe('presentationShowNavigator transition direction', () => {
	function deckWithTransitions(): PptxSlide[] {
		return [
			{ id: 's1', rId: 'rId1', slideNumber: 1, elements: [] } as PptxSlide,
			{
				id: 's2',
				rId: 'rId2',
				slideNumber: 2,
				elements: [],
				transition: { type: 'morph', durationMs: 500 },
			} as PptxSlide,
		];
	}

	it('plays the incoming slide transition on a forward step', () => {
		const { navigator } = makeNavigator(deckWithTransitions());
		navigator.navigate('next');
		expect(navigator.activeTransition()?.transition.type).toBe('morph');
		expect(navigator.activeTransition()?.outgoing.id).toBe('s1');
	});

	it('replays the leaving slide transition on a backward step', () => {
		const { navigator } = makeNavigator(deckWithTransitions());
		navigator.goToSlide(1);
		navigator.navigate('prev');
		// Stepping back onto slide 1 replays slide 2's morph in reverse.
		expect(navigator.activeTransition()?.transition.type).toBe('morph');
		expect(navigator.activeTransition()?.outgoing.id).toBe('s2');
	});
});

describe('presentationShowNavigator end of show', () => {
	it('raises the black end screen by default', () => {
		const harness = makeNavigator(slides(false));
		harness.navigator.navigate('next');
		expect(harness.navigator.endOfShow()).toBeTruthy();
		expect(harness.closes).toBe(0);
	});

	it('raises the black end screen when the option is explicitly on', () => {
		const harness = makeNavigator(slides(false), true);
		harness.navigator.navigate('next');
		expect(harness.navigator.endOfShow()).toBeTruthy();
		expect(harness.closes).toBe(0);
	});

	it('exits the show outright when the option is off', () => {
		const harness = makeNavigator(slides(false), false);
		harness.navigator.navigate('next');
		expect(harness.navigator.endOfShow()).toBeFalsy();
		expect(harness.closes).toBe(1);
	});

	it('exits on a second forward press from the end screen', () => {
		const harness = makeNavigator(slides(false));
		harness.navigator.navigate('next');
		harness.navigator.navigate('next');
		expect(harness.closes).toBe(1);
	});

	it('dismisses the end screen on a backward press without exiting', () => {
		const harness = makeNavigator(slides(false));
		harness.navigator.navigate('next');
		harness.navigator.navigate('prev');
		expect(harness.navigator.endOfShow()).toBeFalsy();
		expect(harness.closes).toBe(0);
	});
});

describe('presentationShowNavigator loopContinuously', () => {
	it('wraps to the first slide instead of ending the show when set', () => {
		const harness = makeNavigator(slides(false, false, false), undefined, {
			loopContinuously: true,
		});
		harness.navigator.goToSlide(2);
		harness.navigator.navigate('next');
		expect(harness.navigator.currentIndex()).toBe(0);
		expect(harness.navigator.endOfShow()).toBeFalsy();
		expect(harness.closes).toBe(0);
	});

	it('still raises the end screen when unset (PowerPoint default)', () => {
		const harness = makeNavigator(slides(false, false, false), undefined, {
			loopContinuously: false,
		});
		harness.navigator.goToSlide(2);
		harness.navigator.navigate('next');
		expect(harness.navigator.currentIndex()).toBe(2);
		expect(harness.navigator.endOfShow()).toBeTruthy();
	});

	it('exits outright when combined with endWithBlackSlide off', () => {
		const harness = makeNavigator(slides(false, false), false, { loopContinuously: false });
		harness.navigator.goToSlide(1);
		harness.navigator.navigate('next');
		expect(harness.closes).toBe(1);
	});
});

describe('presentationShowNavigator authored slide range (p:showPr/p:sldRg)', () => {
	it('restricts forward/backward navigation to the authored range', () => {
		const harness = makeNavigator(slides(false, false, false, false), undefined, {
			authoredRange: { fromIndex: 1, toIndex: 2 },
		});
		harness.navigator.goToSlide(1);
		harness.navigator.navigate('next');
		expect(harness.navigator.currentIndex()).toBe(2);
		harness.navigator.navigate('next');
		// No slide after index 2 within the range: ends the show rather than
		// stepping onto slide index 3, which is outside p:sldRg.
		expect(harness.navigator.endOfShow()).toBeTruthy();
	});

	it('lands Home / End on the range bounds, not the whole deck', () => {
		const harness = makeNavigator(slides(false, false, false, false), undefined, {
			authoredRange: { fromIndex: 1, toIndex: 2 },
		});
		harness.navigator.navigate('last');
		expect(harness.navigator.currentIndex()).toBe(2);
		harness.navigator.navigate('first');
		expect(harness.navigator.currentIndex()).toBe(1);
	});
});

describe('presentationShowNavigator goToLastViewed', () => {
	it('jumps back to the slide the show was on immediately before the current one', () => {
		const harness = makeNavigator(slides(false, false, false, false));
		harness.navigator.goToSlide(2);
		harness.navigator.goToSlide(0);
		harness.navigator.goToLastViewed();
		expect(harness.navigator.currentIndex()).toBe(2);
	});

	it('is a no-op before any navigation has happened', () => {
		const harness = makeNavigator(slides(false, false, false));
		harness.navigator.goToLastViewed();
		expect(harness.navigator.currentIndex()).toBe(0);
		expect(harness.emitted).toStrictEqual([]);
	});
});

describe('presentationShowNavigator syncFromHost', () => {
	it('clears endOfShow on a host-forced jump (customShow return-after restoring the origin)', () => {
		const harness = makeNavigator(slides(false, false));
		harness.navigator.goToSlide(1);
		harness.navigator.navigate('next'); // Runs off the end -> endOfShow.
		expect(harness.navigator.endOfShow()).toBeTruthy();
		harness.navigator.syncFromHost(0);
		expect(harness.navigator.endOfShow()).toBeFalsy();
		expect(harness.navigator.currentIndex()).toBe(0);
	});
});

describe('presentationShowNavigator zoom navigation', () => {
	it('navigates to the zoom target, applying its own transitionDur as an override', () => {
		const { navigator } = makeNavigator(slides(false, false, false, false));
		navigator.navigateToZoomTarget({
			targetSlideIndex: 2,
			returnToParent: false,
			transitionDurationMs: 400,
		});
		expect(navigator.currentIndex()).toBe(2);
		expect(navigator.activeTransition()?.transition).toStrictEqual({
			type: 'zoom',
			durationMs: 400,
		});
	});

	it('arms an excursion and returns to the origin slide once a forward advance passes the target', () => {
		const { navigator } = makeNavigator(slides(false, false, false, false));
		navigator.navigateToZoomTarget({ targetSlideIndex: 2, returnToParent: true });
		expect(navigator.currentIndex()).toBe(2);
		navigator.navigate('next');
		expect(navigator.currentIndex()).toBe(0);
	});

	it('does not arm an excursion when returnToParent is false, so a forward advance continues linearly', () => {
		const { navigator } = makeNavigator(slides(false, false, false, false));
		navigator.navigateToZoomTarget({ targetSlideIndex: 2, returnToParent: false });
		navigator.navigate('next');
		expect(navigator.currentIndex()).toBe(3);
	});
});

// Issue #1146: PowerPoint's `S`, the toolbar button and the menu command.
describe('presentationShowNavigator timed advance', () => {
	it('goes on after each animation build that its time revealed', () => {
		vi.useFakeTimers();
		try {
			const deck = slides(false, false).map((slide) => ({
				...slide,
				transition: { type: 'none', advanceAfterMs: 1000 },
			})) as PptxSlide[];
			let builds = 2;
			const { navigator } = makeNavigator(deck, undefined, { advanceBuild: () => builds-- > 0 });
			navigator.armAutoAdvance(1000);
			vi.advanceTimersByTime(2999);
			expect([builds, navigator.currentIndex()]).toEqual([0, 0]);
			vi.advanceTimersByTime(1);
			expect(navigator.currentIndex()).toBe(1);
		} finally {
			vi.useRealTimers();
		}
	});

	it('leaves a slide at its time though its effect was clicked by hand', () => {
		vi.useFakeTimers();
		try {
			const effect = {
				targetId: 'box',
				trigger: 'onClick',
				presetClass: 'emph',
				presetId: 6,
				durationMs: 100,
			};
			const deck = slides(false, false).map((slide) => ({
				...slide,
				elements: [{ id: 'box', type: 'shape', x: 0, y: 0, width: 10, height: 10 }],
				nativeAnimations: [effect],
				transition: { type: 'none', advanceAfterMs: 1100 },
			})) as unknown as PptxSlide[];
			const { navigator } = makeNavigator(deck);
			navigator.armAutoAdvance(500);
			vi.advanceTimersByTime(1099);
			expect(navigator.currentIndex()).toBe(0);
			vi.advanceTimersByTime(1);
			expect(navigator.currentIndex()).toBe(1);
		} finally {
			vi.useRealTimers();
		}
	});

	it('pauses with the time that was left and stays paused on the next slide', () => {
		vi.useFakeTimers();
		try {
			const deck = slides(false, false, false).map((slide, index) =>
				index < 2 ? { ...slide, transition: { type: 'none', advanceAfterMs: 1000 } } : slide,
			) as PptxSlide[];
			const { navigator } = makeNavigator(deck);
			expect(navigator.autoAdvanceState()).toBe('running');
			navigator.armAutoAdvance(1000);
			vi.advanceTimersByTime(600);
			navigator.toggleAutoAdvance();
			expect(navigator.autoAdvanceState()).toBe('paused');
			navigator.clearAutoAdvance();
			navigator.rearmAutoAdvance(1000);
			vi.advanceTimersByTime(60_000);
			expect(navigator.currentIndex()).toBe(0);

			navigator.toggleAutoAdvance();
			vi.advanceTimersByTime(400);
			expect(navigator.currentIndex()).toBe(1);

			navigator.toggleAutoAdvance();
			navigator.navigate('next');
			// Nothing to pause here, but the paused show still resumes.
			expect(navigator.autoAdvanceState()).toBeUndefined();
			navigator.toggleAutoAdvance();
			navigator.navigate('prev');
			expect(navigator.autoAdvanceState()).toBe('running');
		} finally {
			vi.useRealTimers();
		}
	});
});

describe('presentationShowNavigator while the deck still parses', () => {
	it('goes on by itself once the slide it waits for has arrived', () => {
		vi.useFakeTimers();
		try {
			const deck = slides(false, false);
			const parsed = deck[1]!;
			deck[1] = pendingSlide(1);
			const { navigator } = makeNavigator(deck);
			navigator.armAutoAdvance(1000);
			vi.advanceTimersByTime(5000);
			expect(navigator.currentIndex()).toBe(0);
			deck[1] = parsed;
			vi.advanceTimersByTime(250);
			expect(navigator.currentIndex()).toBe(1);
		} finally {
			vi.useRealTimers();
		}
	});

	it('does not go on after a press on Next that had to wait', () => {
		vi.useFakeTimers();
		try {
			const deck = slides(false, false);
			const parsed = deck[1]!;
			deck[1] = pendingSlide(1);
			const { navigator } = makeNavigator(deck);
			navigator.navigate('next');
			deck[1] = parsed;
			vi.advanceTimersByTime(5000);
			expect(navigator.currentIndex()).toBe(0);
		} finally {
			vi.useRealTimers();
		}
	});
});

describe('presentationShowNavigator slides that change during the show', () => {
	it('goes along with its slide without a transition or a word to the editor', () => {
		const harness = makeNavigator(slides(false, false, false));
		harness.navigator.goToSlide(1);
		harness.navigator.endOfShow.set(true);
		harness.navigator.follow(2, (index) => index + 1);
		expect(harness.navigator.currentIndex()).toBe(2);
		expect(harness.navigator.activeTransition()).toBeNull();
		expect(harness.navigator.endOfShow()).toBe(true);
		expect(harness.emitted).toStrictEqual([1]);
	});
});

describe('presentationShowNavigator after others changed the slides', () => {
	const added = (index: number) => index + 1;

	it('goes back to the same last slide', () => {
		const deck = slides(false, false, false);
		const { navigator } = makeNavigator(deck);
		navigator.goToSlide(2);
		navigator.goToSlide(1);
		deck.unshift(...slides(false));
		navigator.follow(2, added);
		navigator.goToLastViewed();
		expect(navigator.currentIndex()).toBe(3);
	});

	it('has no last slide when that is gone', () => {
		const { navigator } = makeNavigator(slides(false, false, false));
		navigator.goToSlide(2);
		navigator.follow(1, (index) => (index === 0 ? undefined : index - 1));
		navigator.goToLastViewed();
		expect(navigator.currentIndex()).toBe(1);
	});

	it('returns from a zoom to the slide it was clicked on', () => {
		const deck = slides(false, false, false);
		const { navigator } = makeNavigator(deck);
		navigator.navigateToZoomTarget({ targetSlideIndex: 1, returnToParent: true });
		deck.unshift(...slides(false));
		navigator.follow(2, added);
		navigator.navigate('next');
		expect(navigator.currentIndex()).toBe(1);
	});

	it('draws on the slide that took the place of a removed one', () => {
		const setActiveSlide = vi.fn();
		const { navigator } = makeNavigator(slides(false, false), undefined, { setActiveSlide });
		navigator.follow(0, () => undefined);
		expect(setActiveSlide).toHaveBeenLastCalledWith(0);
	});
});
