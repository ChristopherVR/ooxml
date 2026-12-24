import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, beforeEach, expect, test, vi } from 'vitest';

import { PptxViewer } from './PptxViewer';
import { PRESENTER_VIEW_CSS } from './styles/presenter-view-css';

const slide: PptxSlide = { id: 'slide', rId: 'rId1', slideNumber: 1, elements: [] };
let viewer: PptxViewer | undefined;

beforeEach(() => {
	vi.useFakeTimers({ toFake: ['Date', 'setInterval', 'clearInterval'] });
});
afterEach(() => {
	viewer?.destroy();
	viewer = undefined;
	document.body.replaceChildren();
	vi.useRealTimers();
});

function mount(): { host: HTMLElement; viewer: PptxViewer; elapsed: () => string } {
	const host = document.createElement('div');
	document.body.append(host);
	const mounted = new PptxViewer(host);
	viewer = mounted;
	mounted.store.set({ slides: [slide] });
	return {
		host,
		viewer: mounted,
		elapsed: () => host.querySelector<HTMLElement>('.pptxv-presenter [role="progressbar"]')!.title,
	};
}

/** Issue #1175: the elapsed time stayed at 00:00, and Pause and Reset did nothing. */
test('the presenter elapsed time counts, pauses, resumes and resets', () => {
	const { viewer: mounted, elapsed } = mount();
	// Time spent editing before the show does not count.
	vi.advanceTimersByTime(60_000);
	mounted.openPresenterView();
	vi.advanceTimersByTime(65_000);
	expect(elapsed()).toContain('01:05');

	mounted.updatePresenterSnapshot({ paused: true });
	vi.advanceTimersByTime(30_000);
	expect(elapsed()).toContain('01:05');

	mounted.updatePresenterSnapshot({ paused: false });
	vi.advanceTimersByTime(2_000);
	expect(elapsed()).toContain('01:07');

	// Shown at once, before the next tick.
	mounted.updatePresenterSnapshot({ paused: false, elapsedMs: 0 });
	expect(elapsed()).toContain('00:00');
});

test('the timer outlives the console and restarts with the next show', async () => {
	const { viewer: mounted, elapsed } = mount();
	mounted.openPresenterView();
	vi.advanceTimersByTime(5_000);
	mounted.togglePresenterView();
	vi.advanceTimersByTime(5_000);
	mounted.togglePresenterView();
	expect(elapsed()).toContain('00:10');

	await mounted.exitPresentation();
	vi.advanceTimersByTime(60_000);
	mounted.openPresenterView();
	expect(elapsed()).toContain('00:00');
});

/** Issues #1176 and #1178. jsdom has no layout, so the rules themselves are the thing under test. */
test('hides the touch buttons over the console and keeps its navigation unselectable', () => {
	expect(PRESENTER_VIEW_CSS).toMatch(
		/\.pptxv-presenter-open \.pptxv-presentation-touch-controls \{ display: none; \}/u,
	);
	expect(PRESENTER_VIEW_CSS).toMatch(/\.pptxv-presenter-rail-nav \{[^}]*user-select: none/u);
});
