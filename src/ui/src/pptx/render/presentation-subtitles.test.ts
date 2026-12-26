import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import {
	captionBarPlacement,
	captionDisplayText,
	listenForCaptions,
	mergeCaptionResults,
} from './presentation-subtitles';
import type { SpeechRecognitionLite, SpeechResultList } from './presentation-subtitles';

describe('presentation subtitles', () => {
	it('merges stable and interim caption fragments', () => {
		const results = {
			length: 2,
			0: { isFinal: true, length: 1, 0: { transcript: 'Hello ', confidence: 1 } },
			1: { isFinal: false, length: 1, 0: { transcript: 'world', confidence: 1 } },
		} satisfies SpeechResultList;
		expect(mergeCaptionResults(0, results)).toBe('Hello  world');
	});

	it('selects the correct fallback display text', () => {
		expect(captionDisplayText('unsupported', '', 'Unavailable', 'Listening')).toBe('Unavailable');
		expect(captionDisplayText('supported', '', 'Unavailable', 'Listening')).toBe('Listening');
		expect(captionDisplayText('supported', 'Caption', 'Unavailable', 'Listening')).toBe('Caption');
	});

	it('keeps the caption bar off the notes of Presenter View', () => {
		const { left, maxWidth } = captionBarPlacement(true);
		expect(parseFloat(left) + parseFloat(maxWidth) / 2).toBeLessThan(70);
		expect(captionBarPlacement()).toMatchObject({ left: '50%', maxWidth: '80%' });
	});
});

describe('listening for captions', () => {
	beforeEach(() => {
		vi.useFakeTimers();
	});
	afterEach(() => {
		vi.useRealTimers();
	});

	const heard = (transcript: string) => ({
		resultIndex: 0,
		results: { length: 1, 0: { isFinal: true, length: 1, 0: { transcript, confidence: 1 } } },
	});

	function setup() {
		const recognition = {
			start: vi.fn(),
			stop: vi.fn(),
			abort: vi.fn(),
		} as unknown as SpeechRecognitionLite &
			Record<'start' | 'stop' | 'abort', ReturnType<typeof vi.fn>>;
		const onCaption = vi.fn();
		const onFailure = vi.fn();
		const stop = listenForCaptions({
			language: 'nl-NL',
			onCaption,
			onFailure,
			Recognition: function Recognition() {
				return recognition;
			} as unknown as new () => SpeechRecognitionLite,
		});
		return { recognition, onCaption, onFailure, stop };
	}

	it('starts again after the browser ended a session that heard something', () => {
		const { recognition, onCaption } = setup();
		expect(recognition.lang).toBe('nl-NL');
		vi.advanceTimersByTime(5000);
		recognition.onresult!(heard('Welcome'));
		recognition.onend!();
		expect(onCaption).toHaveBeenCalledWith('Welcome');
		expect(recognition.start).toHaveBeenCalledTimes(2);
	});

	it.each([
		['not-allowed', 'blocked'],
		['service-not-allowed', 'blocked'],
		['audio-capture', 'blocked'],
		['language-not-supported', 'unsupported'],
	])('never asks again after %s', (error, state) => {
		const { recognition, onFailure } = setup();
		const { onend } = recognition;
		recognition.onerror!({ error } as unknown as Event);
		onend!();
		vi.advanceTimersByTime(60_000);
		expect(recognition.start).toHaveBeenCalledOnce();
		expect(onFailure.mock.calls).toEqual([[state]]);
	});

	it('waits longer each time while every session ends at once', () => {
		const { recognition } = setup();
		for (let round = 0; round < 20; round += 1) {
			recognition.onerror!({ error: 'network' } as unknown as Event);
			recognition.onend!();
			vi.advanceTimersToNextTimer();
		}
		expect(recognition.start).toHaveBeenCalledTimes(21);
		recognition.onend!();
		vi.advanceTimersByTime(7999);
		expect(recognition.start).toHaveBeenCalledTimes(21);
	});

	it('is silent once stopped, whatever the browser still reports', () => {
		const { recognition, onCaption, stop } = setup();
		const { onresult, onend } = recognition;
		stop();
		expect(recognition.abort).toHaveBeenCalledOnce();
		onresult!(heard('Late'));
		onend!();
		vi.advanceTimersByTime(60_000);
		expect(onCaption).not.toHaveBeenCalled();
		expect(recognition.start).toHaveBeenCalledOnce();
	});

	it('does not start again when it is stopped while it waits', () => {
		const { recognition, stop } = setup();
		recognition.onend!();
		stop();
		vi.advanceTimersByTime(60_000);
		expect(recognition.start).toHaveBeenCalledOnce();
	});

	it('gives a phrase once the browser no longer changes it', () => {
		const { recognition } = setup();
		const onPhrase = vi.fn();
		const stop = listenForCaptions({
			language: 'en-US',
			onCaption: vi.fn(),
			onPhrase,
			onFailure: vi.fn(),
			Recognition: function Recognition() {
				return recognition;
			} as unknown as new () => SpeechRecognitionLite,
		});
		recognition.onresult!({
			resultIndex: 0,
			results: {
				length: 1,
				0: { isFinal: false, length: 1, 0: { transcript: 'We', confidence: 1 } },
			},
		});
		expect(onPhrase).not.toHaveBeenCalled();
		recognition.onresult!(heard('Welcome'));
		expect(onPhrase.mock.calls).toEqual([['Welcome']]);
		stop();
	});

	it('says when the browser cannot listen', () => {
		const onFailure = vi.fn();
		listenForCaptions({ language: 'en-US', onCaption: vi.fn(), onFailure, Recognition: null })();
		expect(onFailure).toHaveBeenCalledWith('unsupported');
	});
});
