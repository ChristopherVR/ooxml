// @vitest-environment jsdom
/** Where the words of a rehearsal come from, and that the voice never leaves the device by itself. */
import type { SpeechProvider, SpokenPhrase } from 'ooxml-core/speech';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { areCaptionsListening, listenForCaptions } from '../render/presentation-subtitles';
import { fakeRecognition } from './coach.test-support';
import { deviceSpeech, installDeviceSpeech, knowsLanguage, listenForWords } from './words';

afterEach(() => vi.unstubAllGlobals());

const sound = { sampleRate: 16_000, subscribe: () => () => undefined };
function listen(source: 'none' | 'device' | 'online' | 'provider', provider?: SpeechProvider) {
	const heard: SpokenPhrase[] = [];
	const at = { now: 0 };
	const onFailure = vi.fn();
	const stop = listenForWords({
		source,
		language: 'en-US',
		provider,
		sound,
		now: () => at.now,
		onPhrase: (phrase) => heard.push(phrase),
		onFailure,
	});
	return { heard, at, onFailure, stop };
}

describe('recognition on the device', () => {
	it('is not there where the browser cannot promise it', async () => {
		fakeRecognition(false);
		expect(await deviceSpeech('en-US')).toBe('unavailable');
		expect(await installDeviceSpeech('en-US')).toBe(false);
	});

	it('asks for the language on the device only, and downloads only when told to', async () => {
		const { available, install } = fakeRecognition(true);
		available.mockResolvedValue('downloadable');
		expect(await deviceSpeech('de-DE')).toBe('downloadable');
		expect(available).toHaveBeenCalledWith({ langs: ['de-DE'], processLocally: true });
		expect(install).not.toHaveBeenCalled();
		available.mockResolvedValue('available');
		expect(await installDeviceSpeech('de-DE')).toBe(true);
		expect(install).toHaveBeenCalledWith({ langs: ['de-DE'], processLocally: true });
	});

	it('counts as missing when the browser refuses to say', async () => {
		fakeRecognition(true).available.mockRejectedValue(new Error('No'));
		expect(await deviceSpeech('en-US')).toBe('unavailable');
	});

	it('gives each phrase the time of its first guess', () => {
		const speech = fakeRecognition(true);
		const { heard, at, stop } = listen('device');
		expect(speech.made).toMatchObject([{ processLocally: true, lang: 'en-US', isOn: true }]);
		at.now = 1000;
		speech.guess('good');
		at.now = 1800;
		speech.say('good morning');
		expect(heard).toEqual([{ text: 'good morning', startMs: 1000, endMs: 1800 }]);
		stop();
		speech.say('late');
		expect(heard).toHaveLength(1);
		expect(speech.made[0]?.isOn).toBe(false);
	});

	it('counts a phrase once when the browser gives it twice', () => {
		const speech = fakeRecognition(true);
		const { heard } = listen('device');
		speech.say('good morning');
		speech.say('good morning');
		speech.say('and welcome');
		expect(heard.map(({ text }) => text)).toEqual(['good morning', 'and welcome']);
	});

	it('never starts in a browser that would send the sound', () => {
		const speech = fakeRecognition(false);
		const { onFailure } = listen('device');
		expect(onFailure).toHaveBeenCalledOnce();
		expect(speech.made.every(({ isOn }) => !isOn)).toBe(true);
	});

	it('does not go on online after a failure', () => {
		const speech = fakeRecognition(true);
		const { onFailure } = listen('device');
		speech.fail('not-allowed');
		expect(onFailure).toHaveBeenCalledOnce();
		expect(speech.made).toHaveLength(1);
	});
});

it('gives way to live captions', () => {
	const speech = fakeRecognition(true);
	const { onFailure } = listen('device');
	expect(areCaptionsListening()).toBe(false);
	const stopCaptions = listenForCaptions({
		language: 'en-US',
		onCaption: () => undefined,
		onFailure: () => undefined,
	});
	expect(areCaptionsListening()).toBe(true);
	expect(onFailure).toHaveBeenCalledOnce();
	expect(speech.made.map(({ isOn }) => isOn)).toEqual([false, true]);
	expect(listen('device').onFailure).toHaveBeenCalledOnce();
	stopCaptions();
	expect(areCaptionsListening()).toBe(false);
});

it('listens to nothing without a source', () => {
	const speech = fakeRecognition(true);
	listen('none').stop();
	expect(speech.made).toHaveLength(0);
});

describe('a provider of the host', () => {
	it('gets the sound and the language, and a signal that ends it', async () => {
		const speech = fakeRecognition(true);
		let end: (() => void) | undefined;
		const provider: SpeechProvider = {
			name: 'Own',
			listen: vi.fn(async (_, { signal, onPhrase }) => {
				onPhrase({ text: 'hello', startMs: 100, endMs: 400 });
				await new Promise<void>((resolve) => {
					end = resolve;
					signal.addEventListener('abort', () => resolve());
				});
				onPhrase({ text: 'late', startMs: 0, endMs: 1 });
			}),
		};
		const { heard, onFailure, stop } = listen('provider', provider);
		await vi.waitFor(() => expect(end).toBeDefined());
		expect(provider.listen).toHaveBeenCalledWith(
			sound,
			expect.objectContaining({ language: 'en-US' }),
		);
		stop();
		await Promise.resolve();
		await Promise.resolve();
		expect(heard).toEqual([{ text: 'hello', startMs: 100, endMs: 400 }]);
		expect(onFailure).not.toHaveBeenCalled();
		expect(speech.made).toHaveLength(0);
	});

	it('tells when it stopped, and nothing else takes over', async () => {
		const speech = fakeRecognition(true);
		const { onFailure } = listen('provider', {
			name: 'Own',
			listen: async () => {
				throw new Error('Offline');
			},
		});
		await vi.waitFor(() => expect(onFailure).toHaveBeenCalledOnce());
		expect(speech.made).toHaveLength(0);
	});

	it('is offered for the languages it knows', () => {
		const provider = { name: 'Own', languages: ['en', 'pt-BR'], listen: async () => undefined };
		expect(knowsLanguage(provider, 'en-GB')).toBe(true);
		expect(knowsLanguage(provider, 'pt-BR')).toBe(true);
		expect(knowsLanguage(provider, 'pt-PT')).toBe(false);
		expect(knowsLanguage({ name: 'Any', listen: async () => undefined }, 'fi-FI')).toBe(true);
	});
});
