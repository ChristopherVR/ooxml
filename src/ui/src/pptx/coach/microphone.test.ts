// @vitest-environment jsdom
/** The microphone of a rehearsal: how it is asked for, measured, muted and let go. */
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import { fakeSound } from './coach.test-support';
import { openMicrophone, type Microphone } from './microphone';

beforeEach(() => {
	vi.useFakeTimers();
});
afterEach(() => {
	vi.useRealTimers();
	vi.unstubAllGlobals();
});

it.each([
	['NotAllowedError', 'denied'],
	['SecurityError', 'denied'],
	['NotFoundError', 'noMicrophone'],
])('names the failure %s', async (name, failure) => {
	fakeSound().getUserMedia.mockRejectedValue(new DOMException('No', name));
	expect(await openMicrophone(window)).toBe(failure);
});

it('says when the page has no microphone to ask for', async () => {
	fakeSound();
	vi.stubGlobal('navigator', {});
	expect(await openMicrophone(window)).toBe('unsupported');
});

it('gives the samples since the last block, silence while muted, and lets go', async () => {
	const sound = fakeSound();
	const microphone = (await openMicrophone(window)) as Microphone;
	const blocks: Array<[number, number]> = [];
	microphone.subscribe((samples) => blocks.push([samples.length, samples[0]!]));
	sound.play(0.1, 0.5);
	vi.advanceTimersByTime(100);
	expect(blocks).toEqual([[1600, 0.5]]);
	vi.advanceTimersByTime(100);
	expect(blocks).toHaveLength(1);

	microphone.mute(true);
	expect(sound.track.enabled).toBe(false);
	microphone.mute(false);
	expect(sound.track.enabled).toBe(true);

	microphone.stop();
	sound.play(0.1, 0.5);
	vi.advanceTimersByTime(500);
	expect(blocks).toHaveLength(1);
	expect(sound.track.stop).toHaveBeenCalled();
	expect(sound.isClosed()).toBe(true);
	expect(() => microphone.stop()).not.toThrow();
});

it('tells when the microphone was unplugged', async () => {
	const sound = fakeSound();
	const microphone = (await openMicrophone(window)) as Microphone;
	const onLost = vi.fn();
	microphone.onLost = onLost;
	sound.track.dispatchEvent(new Event('ended'));
	expect(onLost).toHaveBeenCalledOnce();
	microphone.stop();
});
