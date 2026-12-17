import { describe, it, expect, vi } from 'vitest';

import {
	acceptsPresentationInput,
	audienceSlideToFollow,
	endAudienceDisplay,
	isAudienceDisplayHash,
	mayLeaveSlideShow,
} from './audience-display';

describe('isAudienceDisplayHash', () => {
	it('matches the bare audience hash and the nonce form', () => {
		expect(isAudienceDisplayHash('#pptx-audience')).toBeTruthy();
		expect(isAudienceDisplayHash('#pptx-audience&nonce=1a2b')).toBeTruthy();
	});

	it('rejects anything else', () => {
		expect(isAudienceDisplayHash('')).toBeFalsy();
		expect(isAudienceDisplayHash('#slide-3')).toBeFalsy();
		expect(isAudienceDisplayHash(undefined)).toBeFalsy();
	});
});

describe('mayLeaveSlideShow', () => {
	it('refuses for an audience display', () => {
		expect(mayLeaveSlideShow(true)).toBeFalsy();
	});

	it('allows for an ordinary presenter tab', () => {
		expect(mayLeaveSlideShow(false)).toBeTruthy();
	});
});

describe('endAudienceDisplay', () => {
	it('closes the tab and reports that no fallback screen is needed', () => {
		const close = vi.fn();
		const win = { close, closed: true } as unknown as Window;
		expect(endAudienceDisplay(win)).toBeFalsy();
		expect(close).toHaveBeenCalledOnce();
	});

	it('asks for the end-of-show screen when the tab stays open', () => {
		const win = { close: vi.fn(), closed: false } as unknown as Window;
		expect(endAudienceDisplay(win)).toBeTruthy();
	});

	it('asks for the end-of-show screen when close() is refused', () => {
		const win = {
			close: () => {
				throw new Error('refused');
			},
			closed: false,
		} as unknown as Window;
		expect(endAudienceDisplay(win)).toBeTruthy();
	});
});

describe('acceptsPresentationInput', () => {
	it('refuses for an audience display', () => {
		// Its own keyboard/clicks must not navigate: it would drift off the
		// presenter's slide and be yanked back by the next snapshot.
		expect(acceptsPresentationInput(true)).toBeFalsy();
	});

	it('allows for an ordinary presenter tab', () => {
		expect(acceptsPresentationInput(false)).toBeTruthy();
	});
});

describe('audienceSlideToFollow', () => {
	it('waits for the deck when the presenter names a slide it has not loaded yet', () => {
		expect(audienceSlideToFollow(6, 0, 0)).toBeNull();
	});

	it('follows the remembered slide once the deck has it', () => {
		expect(audienceSlideToFollow(6, 7, 0)).toBe(6);
	});

	it('stays put on the slide already shown or for an invalid index', () => {
		expect(audienceSlideToFollow(3, 7, 3)).toBeNull();
		expect(audienceSlideToFollow(-1, 7, 0)).toBeNull();
		expect(audienceSlideToFollow(Number.NaN, 7, 0)).toBeNull();
	});
});
