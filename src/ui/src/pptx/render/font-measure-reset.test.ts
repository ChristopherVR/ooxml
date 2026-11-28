// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';

import { FONT_SET_CHANGE_EVENT } from '../../fonts/host-fonts';
import { resetFontMeasurementCaches, watchFontMeasurementCaches } from './font-measure-reset';
import { measureFontBoxWithCanvas } from './paragraph-baseline';

afterEach(() => {
	vi.restoreAllMocks();
});

/** A 2D context whose font boxes come from `ascent`, so a re-measure is observable. */
function stubCanvas(ascent: { value: number }) {
	const context = {
		font: '',
		measureText: () => ({ fontBoundingBoxAscent: ascent.value, fontBoundingBoxDescent: 3 }),
	};
	const create = document.createElement.bind(document);
	vi.spyOn(document, 'createElement').mockImplementation(((tag: string) =>
		tag === 'canvas'
			? ({ getContext: () => context } as unknown as HTMLCanvasElement)
			: create(tag)) as typeof document.createElement);
}

describe('resetFontMeasurementCaches', () => {
	it('drops cached font boxes so the next measure describes the faces now registered', () => {
		resetFontMeasurementCaches();
		const ascent = { value: 10 };
		stubCanvas(ascent);
		// A generic family is always settled, so its box is cached.
		expect(measureFontBoxWithCanvas('20px serif')?.ascent).toBe(10);
		ascent.value = 12;
		expect(measureFontBoxWithCanvas('20px serif')?.ascent).toBe(10);
		resetFontMeasurementCaches();
		expect(measureFontBoxWithCanvas('20px serif')?.ascent).toBe(12);
		resetFontMeasurementCaches();
	});

	it('runs on the host-font change event of a watched set, once per set', () => {
		const events = new EventTarget();
		const set = {
			addEventListener: vi.fn(events.addEventListener.bind(events)),
			dispatchEvent: events.dispatchEvent.bind(events),
		} as unknown as FontFaceSet;
		watchFontMeasurementCaches(set);
		watchFontMeasurementCaches(set);
		expect(set.addEventListener).toHaveBeenCalledTimes(1);

		resetFontMeasurementCaches();
		const ascent = { value: 10 };
		stubCanvas(ascent);
		expect(measureFontBoxWithCanvas('18px serif')?.ascent).toBe(10);
		ascent.value = 14;
		set.dispatchEvent(new Event(FONT_SET_CHANGE_EVENT));
		expect(measureFontBoxWithCanvas('18px serif')?.ascent).toBe(14);
		resetFontMeasurementCaches();
	});
});
