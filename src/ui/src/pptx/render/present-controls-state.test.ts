import { describe, expect, it } from 'vitest';

import { resolveCustomization } from './customization/customization-resolve';
import {
	presentMenuVisibility,
	isSubtitlesControlVisible,
} from './customization/customization-surfaces';
import { presenterConsoleViewState } from './present-controls-state';
import { createInitialPresentationSnapshot } from './presentation-session';
import { PRESENTER_CONSOLE_ORDER } from './presenter-chrome';

describe('slide show commands outside the ribbon', () => {
	it('keeps the present commands when Set Up and Captions are hidden', () => {
		const resolved = resolveCustomization({
			ribbon: { hiddenGroups: ['slideShow.setUp', 'slideShow.captions'] },
		});
		expect(presentMenuVisibility(resolved)).toStrictEqual({
			presenterView: true,
			rehearseTimings: false,
			setUpSlideShow: false,
			broadcast: true,
			subtitles: false,
		});
		const snapshot = { ...createInitialPresentationSnapshot(), subtitlesVisible: true };
		const strip = presenterConsoleViewState(snapshot, false, isSubtitlesControlVisible(resolved));
		expect(strip.controls).toStrictEqual(PRESENTER_CONSOLE_ORDER.filter((id) => id !== 'captions'));
		expect(strip.active).not.toContain('captions');
	});

	it('honours individual buttons independently of their siblings', () => {
		const resolved = resolveCustomization({
			ribbon: {
				hiddenButtons: [
					'slideShow.present.presenterView',
					'slideShow.setUp.setUpSlideShow',
					'slideShow.captions.subtitleSettings',
				],
			},
		});
		expect(presentMenuVisibility(resolved)).toStrictEqual({
			presenterView: false,
			rehearseTimings: true,
			setUpSlideShow: false,
			broadcast: true,
			subtitles: true,
		});
		expect(
			presenterConsoleViewState(
				createInitialPresentationSnapshot(),
				true,
				isSubtitlesControlVisible(resolved),
			).controls,
		).toBeUndefined();
	});

	it('respects both the legacy Broadcast switch and the ribbon control', () => {
		expect(
			presentMenuVisibility(resolveCustomization({ capabilities: { share: false } })).broadcast,
		).toBe(false);
		expect(presentMenuVisibility(resolveCustomization(undefined), ['broadcast']).broadcast).toBe(
			false,
		);
		const resolved = resolveCustomization({
			ribbon: { hiddenButtons: ['slideShow.present.broadcast', 'slideShow.setUp.rehearseTimings'] },
		});
		expect(presentMenuVisibility(resolved)).toMatchObject({
			broadcast: false,
			presenterView: true,
			rehearseTimings: false,
			setUpSlideShow: true,
		});
	});
});
