import { describe, expect, it } from 'vitest';

import {
	PRESENTER_LAYOUT_METRICS,
	presenterConsoleSlideFit,
	presenterSlideFit,
} from './presenter-chrome-metrics';
import {
	MOBILE_PRESENTER_MAIN_PADDING,
	MOBILE_PRESENTER_SLIDE_MAX_WIDTH,
	MOBILE_PRESENTER_UNMEASURED_WIDTH,
	mobilePresenterLayout,
	mobilePresenterOrientation,
	mobilePresenterSlideFit,
} from './presenter-mobile';

/**
 * The presenter consoles size their current slide from the space they have.
 *
 * Vue's phone console drew it 640px wide on any screen, so a phone cut the
 * slide off at both edges, and the Vue and Svelte split-screen consoles drew it
 * in a fixed 760 x 460 box, which a narrow pane clipped the same way.
 */

const WIDE = { width: 960, height: 540 };
const PAD = MOBILE_PRESENTER_MAIN_PADDING * 2;

describe('presenterSlideFit', () => {
	it('contain-fits a slide keeping its aspect ratio', () => {
		expect(presenterSlideFit(WIDE, 480, 1000)).toEqual({ width: 480, height: 270, scale: 0.5 });
		expect(presenterSlideFit(WIDE, 1000, 270)).toEqual({ width: 480, height: 270, scale: 0.5 });
	});

	it('takes an unbounded height', () => {
		expect(presenterSlideFit(WIDE, 336, Infinity).height).toBeCloseTo(189);
	});

	it('never divides by an unknown canvas or returns a negative box', () => {
		expect(presenterSlideFit({ width: 0, height: 0 }, 300, 300)).toEqual({
			width: 0,
			height: 0,
			scale: 1,
		});
		expect(presenterSlideFit(WIDE, -10, 100).width).toBe(0);
		expect(presenterSlideFit(WIDE, Infinity, Infinity).scale).toBe(1);
	});
});

describe('presenterConsoleSlideFit', () => {
	const m = PRESENTER_LAYOUT_METRICS;

	it('fits the measured pane less its padding and the slide label', () => {
		// A 412px phone running the split-screen console (Svelte, Vanilla).
		const fit = presenterConsoleSlideFit(WIDE, { width: 152, height: 600 });
		expect(fit.width).toBeCloseTo(152 - m.mainPadding * 2);
		expect(fit.width / fit.height).toBeCloseTo(WIDE.width / WIDE.height);
		const short = presenterConsoleSlideFit(WIDE, { width: 900, height: 300 });
		expect(short.height).toBeCloseTo(300 - m.mainPadding * 2 - m.mainLabelAllowance);
	});

	it('keeps the old notional box until the pane is measured', () => {
		const fit = presenterConsoleSlideFit(WIDE, { width: 0, height: 0 });
		expect(fit.scale).toBeCloseTo(
			Math.min(m.mainFallbackWidth / WIDE.width, m.mainFallbackHeight / WIDE.height),
		);
	});
});

describe('the phone console layout', () => {
	it('is portrait until measured and landscape only when wider than tall', () => {
		expect(mobilePresenterOrientation({ width: 0, height: 0 })).toBe('portrait');
		expect(mobilePresenterOrientation({ width: 360, height: 740 })).toBe('portrait');
		expect(mobilePresenterOrientation({ width: 915, height: 412 })).toBe('landscape');
	});

	it('fits a 360px-wide phone in portrait with the deck aspect', () => {
		const fit = mobilePresenterSlideFit(WIDE, { width: 360, height: 300 }, 'portrait');
		expect(fit.width).toBeCloseTo(360 - PAD);
		expect(fit.height).toBeCloseTo((360 - PAD) * (540 / 960));
		expect(fit.scale).toBeCloseTo((360 - PAD) / 960);
	});

	it('caps the width on a large phone', () => {
		const fit = mobilePresenterSlideFit(WIDE, { width: 760, height: 0 }, 'portrait');
		expect(fit.width).toBe(MOBILE_PRESENTER_SLIDE_MAX_WIDTH);
	});

	it('fits the height too in landscape', () => {
		const fit = mobilePresenterSlideFit(WIDE, { width: 700, height: 352 }, 'landscape');
		expect(fit.height).toBeCloseTo(352 - PAD);
		expect(fit.width).toBeLessThanOrEqual(700 - PAD);
		expect(fit.width / fit.height).toBeCloseTo(960 / 540);
	});

	it('draws narrower than any phone before the pane is measured', () => {
		const fit = mobilePresenterSlideFit(WIDE, { width: 0, height: 0 }, 'portrait');
		expect(fit.width).toBe(MOBILE_PRESENTER_UNMEASURED_WIDTH);
	});

	it('keeps the single column in portrait and sets the grid in landscape', () => {
		const portrait = mobilePresenterLayout(
			WIDE,
			{ width: 360, height: 740 },
			{ width: 360, height: 0 },
		);
		expect(portrait.orientation).toBe('portrait');
		expect(portrait.root).toEqual({});
		expect(portrait.notes).toEqual({});
		expect(portrait.main.padding).toBe(`${String(MOBILE_PRESENTER_MAIN_PADDING)}px`);

		const landscape = mobilePresenterLayout(
			WIDE,
			{ width: 915, height: 412 },
			{ width: 700, height: 352 },
		);
		expect(landscape.orientation).toBe('landscape');
		expect(landscape.root.display).toBe('grid');
		for (const area of ['header', 'tools', 'main', 'next', 'notes', 'controls'] as const) {
			expect(landscape.root.gridTemplateAreas).toContain(area);
			expect(landscape[area].gridArea).toBe(area);
		}
		expect(landscape.slide.height).toBeCloseTo(352 - PAD);
	});
});
