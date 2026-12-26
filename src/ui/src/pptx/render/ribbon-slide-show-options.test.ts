import { describe, expect, it } from 'vitest';

import {
	SLIDE_SHOW_OPTIONS,
	readSlideShowOption,
	slideShowOptionChange,
} from './ribbon-slide-show-options';

describe('slideShowOptions catalogue', () => {
	it('declares only the unsupported option as disabled, rather than shipping it silently inert', () => {
		expect(
			SLIDE_SHOW_OPTIONS.filter((option) => option.unsupported).map((option) => option.id),
		).toStrictEqual(['keepUpdated']);
	});
});

describe('readSlideShowOption', () => {
	it('defaults all supported options ON, matching PowerPoint', () => {
		expect(readSlideShowOption(undefined, 'useTimings')).toBeTruthy();
		expect(readSlideShowOption({}, 'playNarrations')).toBeTruthy();
		expect(readSlideShowOption({}, 'mediaControls')).toBeTruthy();
	});

	it('reflects what the deck actually says', () => {
		expect(readSlideShowOption({ advanceMode: 'manual' }, 'useTimings')).toBeFalsy();
		expect(readSlideShowOption({ showWithNarration: false }, 'playNarrations')).toBeFalsy();
		expect(readSlideShowOption({ showMediaControls: false }, 'mediaControls')).toBeFalsy();
	});

	it('reads unsupported options as off', () => {
		expect(readSlideShowOption({}, 'keepUpdated')).toBeFalsy();
	});
});

describe('slideShowOptionChange', () => {
	it('maps Use Timings onto the advance mode the playback path reads', () => {
		expect(slideShowOptionChange('useTimings', false)).toStrictEqual({ advanceMode: 'manual' });
		expect(slideShowOptionChange('useTimings', true)).toStrictEqual({ advanceMode: 'useTimings' });
	});

	it('maps Play Narrations onto p:showPr/@showNarration', () => {
		expect(slideShowOptionChange('playNarrations', false)).toStrictEqual({
			showWithNarration: false,
		});
	});

	it('maps Show Media Controls onto p14:showMediaCtrls', () => {
		expect(slideShowOptionChange('mediaControls', false)).toStrictEqual({
			showMediaControls: false,
		});
		expect(slideShowOptionChange('mediaControls', true)).toStrictEqual({
			showMediaControls: true,
		});
	});

	it('has no change to commit for an unsupported option', () => {
		expect(slideShowOptionChange('keepUpdated', true)).toBeNull();
	});
});
