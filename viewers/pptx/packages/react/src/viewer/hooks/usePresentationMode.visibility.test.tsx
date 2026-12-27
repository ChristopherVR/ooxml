// @vitest-environment happy-dom
/**
 * Issue #132: a hidden tab must pause the running show. The auto-advance timer
 * is cancelled while `document.hidden` (a deck must not run on unseen) and is
 * re-armed for the CURRENT slide when the tab becomes visible again.
 */
import { pendingSlide } from 'ooxml-ui/pptx';
import type { PptxSlide, PptxSlideTransition } from 'pptx-viewer-core';
import React, { act, useRef } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';

import { usePresentationMode } from './usePresentationMode';
import type { UsePresentationModeResult } from './usePresentationMode';

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	// jsdom reports hasFocus() false by default; the visibility-pause helper
	// treats an unfocused window as suspended, so pin the baseline to focused.
	vi.spyOn(document, 'hasFocus').mockReturnValue(true);
	vi.useFakeTimers();
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => {
		root.unmount();
	});
	container.remove();
	setDocumentVisibility('visible');
	vi.useRealTimers();
});

function setDocumentVisibility(state: 'visible' | 'hidden'): void {
	Object.defineProperty(document, 'visibilityState', {
		configurable: true,
		get: () => state,
	});
	document.dispatchEvent(new Event('visibilitychange'));
}

/** Two-slide deck; slide 0 auto-advances after 1 s (`p:transition/@advTm`). */
function autoAdvancingDeck(): PptxSlide[] {
	return [
		{
			id: 's1',
			rId: 'rId1',
			elements: [],
			transition: { advanceAfterMs: 1000 } as PptxSlideTransition,
		} as PptxSlide,
		{ id: 's2', rId: 'rId2', elements: [] } as PptxSlide,
	];
}

let latest: UsePresentationModeResult | undefined;

function Harness({
	onSetActiveSlideIndex,
	slides = autoAdvancingDeck(),
}: {
	onSetActiveSlideIndex: (index: number) => void;
	slides?: PptxSlide[];
}): React.ReactElement {
	const containerRef = useRef<HTMLDivElement | null>(null);
	latest = usePresentationMode({
		mode: 'present',
		slides,
		visibleSlideIndexes: [0, 1],
		activeSlideIndex: 0,
		containerRef,
		onSetMode: () => {},
		onSetActiveSlideIndex,
	});
	return <div ref={containerRef} />;
}

describe('usePresentationMode visibility pause', () => {
	it('auto-advances normally while the tab stays visible (baseline)', () => {
		const onSetActiveSlideIndex = vi.fn();
		act(() => {
			root.render(<Harness onSetActiveSlideIndex={onSetActiveSlideIndex} />);
		});

		act(() => {
			vi.advanceTimersByTime(1000);
		});
		expect(onSetActiveSlideIndex).toHaveBeenCalledWith(1);
	});

	it('cancels the auto-advance timer while hidden and re-arms it on visible', () => {
		const onSetActiveSlideIndex = vi.fn();
		act(() => {
			root.render(<Harness onSetActiveSlideIndex={onSetActiveSlideIndex} />);
		});

		// Hide before the 1 s advance fires: the pending timer must be cancelled.
		act(() => {
			setDocumentVisibility('hidden');
		});
		act(() => {
			vi.advanceTimersByTime(5000);
		});
		expect(onSetActiveSlideIndex).not.toHaveBeenCalled();

		// Back to visible: auto-advance re-arms for the current slide (index 0),
		// so the show moves on after that slide's full 1 s delay.
		act(() => {
			setDocumentVisibility('visible');
		});
		act(() => {
			vi.advanceTimersByTime(999);
		});
		expect(onSetActiveSlideIndex).not.toHaveBeenCalled();
		act(() => {
			vi.advanceTimersByTime(1);
		});
		expect(onSetActiveSlideIndex).toHaveBeenCalledWith(1);
	});
});

// Issue #1146: PowerPoint's `S` holds a show that advances on its timings.
describe('usePresentationMode pause', () => {
	const pressS = (): void => {
		act(() => {
			window.dispatchEvent(new KeyboardEvent('keydown', { key: 's', bubbles: true }));
		});
	};
	const tick = (ms: number): void => {
		act(() => {
			vi.advanceTimersByTime(ms);
		});
	};

	it('pauses on S, stays paused while the tab hides, and resumes with the time left', () => {
		const onSetActiveSlideIndex = vi.fn();
		act(() => {
			root.render(<Harness onSetActiveSlideIndex={onSetActiveSlideIndex} />);
		});
		expect(latest?.autoAdvanceState).toBe('running');
		tick(600);
		pressS();
		expect(latest?.autoAdvanceState).toBe('paused');

		act(() => {
			setDocumentVisibility('hidden');
			setDocumentVisibility('visible');
		});
		tick(60_000);
		expect(onSetActiveSlideIndex).not.toHaveBeenCalled();

		pressS();
		tick(399);
		expect(onSetActiveSlideIndex).not.toHaveBeenCalled();
		tick(1);
		expect(onSetActiveSlideIndex).toHaveBeenCalledWith(1);
		// The next slide has no timing, so there is nothing left to pause.
		expect(latest?.autoAdvanceState).toBeUndefined();
	});
});

describe('usePresentationMode timed advance', () => {
	it.each([0, 1, 2])('leaves a slide with effects at its time, %i of them clicked by hand', (n) => {
		const onSetActiveSlideIndex = vi.fn();
		const [first, second] = autoAdvancingDeck();
		const built = {
			...first,
			elements: [{ id: 'box', type: 'shape', x: 0, y: 0, width: 10, height: 10 }],
			nativeAnimations: [1, 2].map(() => ({
				targetId: 'box',
				trigger: 'onClick',
				presetClass: 'emph',
				presetId: 6,
				durationMs: 50,
			})),
		} as unknown as PptxSlide;
		act(() => {
			root.render(
				<Harness onSetActiveSlideIndex={onSetActiveSlideIndex} slides={[built, second!]} />,
			);
		});
		for (let click = 0; click < n; click++) {
			act(() => {
				latest!.movePresentationSlide(1, 'explicit');
			});
		}
		for (const ms of [300, 350, 349]) {
			act(() => {
				vi.advanceTimersByTime(ms);
			});
		}
		expect(onSetActiveSlideIndex).not.toHaveBeenCalled();
		act(() => {
			vi.advanceTimersByTime(1);
		});
		expect(onSetActiveSlideIndex).toHaveBeenCalledWith(1);
	});
});

describe('usePresentationMode while the deck still parses', () => {
	it('goes on by itself once the slide it waits for has arrived', () => {
		const onSetActiveSlideIndex = vi.fn();
		const [first, second] = autoAdvancingDeck();
		const show = (slides: PptxSlide[]): void => {
			act(() => {
				root.render(<Harness onSetActiveSlideIndex={onSetActiveSlideIndex} slides={slides} />);
			});
		};
		show([first!, pendingSlide(1)]);
		act(() => {
			vi.advanceTimersByTime(5000);
		});
		expect(onSetActiveSlideIndex).not.toHaveBeenCalled();
		show([first!, second!]);
		act(() => {
			vi.advanceTimersByTime(250);
		});
		expect(onSetActiveSlideIndex).toHaveBeenCalledWith(1);
	});
});
