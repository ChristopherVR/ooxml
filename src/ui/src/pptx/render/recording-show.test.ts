// @vitest-environment jsdom
/** A show that is recorded waits for the speaker, ends, and keeps earlier narrations silent. */
import type { PptxSlide } from 'ooxml-core/pptx';
import { afterEach, expect, it } from 'vitest';

import { isCrossSlideAudio } from './cross-slide-audio';
import { silenceNarration } from './media-playback';
import { isClickAdvanceAllowed, resolveAutoAdvanceDelayMs } from './presentation-setup';
import { resolveShowForward } from './presentation-show-step';
import { isRecordingShow, markRecordingShow } from './recording-show';

afterEach(() => markRecordingShow(document, false));

const slide = {
	id: 'a',
	elements: [],
	transition: { type: 'none', advanceOnClick: false, advanceAfterMs: 500 },
} as unknown as PptxSlide;

it('uses the timings and clicks of the slide in any other show', () => {
	expect(isRecordingShow()).toBe(false);
	expect(resolveAutoAdvanceDelayMs(slide)).toBe(500);
	expect(isClickAdvanceAllowed(slide)).toBe(false);
	markRecordingShow(document, true);
	expect(isRecordingShow()).toBe(true);
	expect(resolveAutoAdvanceDelayMs(slide)).toBeUndefined();
	expect(isClickAdvanceAllowed(slide)).toBe(true);
});

it('ends after the last slide although the show is set to loop', () => {
	const forward = () =>
		resolveShowForward({
			currentIndex: 1,
			currentSlide: slide,
			showOrder: [0, 1],
			endOfShow: false,
			loop: true,
			endWithBlackSlide: true,
			advanceBuild: () => false,
		});
	expect(forward()).toEqual({ kind: 'go', index: 0 });
	markRecordingShow(document, true);
	expect(forward()).toEqual({ kind: 'end-screen' });
});

it('silences a narration, and no other sound', () => {
	const audio = document.createElement('audio');
	const heard = (isNarration: boolean, playNarrations: boolean) => {
		audio.muted = false;
		silenceNarration(audio, { isNarration }, playNarrations);
		return !audio.muted;
	};
	expect([heard(true, true), heard(true, false), heard(false, false)]).toEqual([true, false, true]);
	markRecordingShow(document, true);
	expect([heard(true, true), heard(false, true)]).toEqual([false, true]);
	// The reader's own choice for another sound stays.
	audio.muted = true;
	silenceNarration(audio, {}, true);
	expect(audio.muted).toBe(true);
});

it('plays a narration on its slide only', () => {
	const sound = {
		id: 'x',
		type: 'media',
		mediaType: 'audio',
		playAcrossSlides: true,
		x: 0,
		y: 0,
		width: 1,
		height: 1,
	} as const;
	expect(isCrossSlideAudio(sound)).toBe(true);
	expect(isCrossSlideAudio({ ...sound, isNarration: true })).toBe(false);
});
