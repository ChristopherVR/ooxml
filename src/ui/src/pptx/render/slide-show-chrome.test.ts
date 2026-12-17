// @vitest-environment happy-dom
import { afterEach, describe, expect, it } from 'vitest';

import { translationsEn } from '../i18n/translations-en';
import {
	AUDIENCE_DISPLAY_ATTRIBUTE,
	AUDIENCE_DISPLAY_CLASS,
	END_OF_SLIDE_SHOW_AUDIENCE_KEY,
	END_OF_SLIDE_SHOW_EXIT_KEY,
	slideShowChrome,
} from './slide-show-chrome';

describe('slideShowChrome', () => {
	afterEach(() => {
		window.history.replaceState(null, '', window.location.pathname);
	});

	it('gives an ordinary show every control and an end screen that exits', () => {
		const chrome = slideShowChrome(false);
		expect(chrome).toMatchObject({
			audience: false,
			toolbar: true,
			touchControls: true,
			contextMenu: true,
			inkInput: true,
			stageInput: true,
			localCaptions: true,
			endScreenExits: true,
			endScreenLabelKey: END_OF_SLIDE_SHOW_EXIT_KEY,
			rootClass: null,
		});
		expect(chrome.rootAttributes).toEqual({});
	});

	it('makes an audience display a mirror: no show chrome, no input, no exit prompt (#1138)', () => {
		const chrome = slideShowChrome(true);
		expect(chrome).toMatchObject({
			audience: true,
			toolbar: false,
			touchControls: false,
			contextMenu: false,
			inkInput: false,
			stageInput: false,
			localCaptions: false,
			endScreenExits: false,
			endScreenLabelKey: END_OF_SLIDE_SHOW_AUDIENCE_KEY,
			rootClass: AUDIENCE_DISPLAY_CLASS,
		});
		expect(chrome.rootAttributes).toEqual({ [AUDIENCE_DISPLAY_ATTRIBUTE]: '' });
	});

	it('returns a stable, frozen descriptor per role', () => {
		expect(slideShowChrome(true)).toBe(slideShowChrome(true));
		expect(slideShowChrome(false)).toBe(slideShowChrome(false));
		expect(Object.isFrozen(slideShowChrome(true))).toBeTruthy();
	});

	it('reads the audience hash when no role is passed', () => {
		expect(slideShowChrome().audience).toBeFalsy();
		window.history.replaceState(null, '', '#pptx-audience&nonce=abc');
		expect(slideShowChrome().audience).toBeTruthy();
	});

	it('names English captions for both end screens, the audience one without "click"', () => {
		const exit = translationsEn[END_OF_SLIDE_SHOW_EXIT_KEY];
		const audience = translationsEn[END_OF_SLIDE_SHOW_AUDIENCE_KEY];
		expect(exit).toMatch(/click/i);
		expect(audience).toBeTruthy();
		expect(audience).not.toMatch(/click/i);
	});
});
