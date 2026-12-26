/**
 * Where the words of a rehearsal come from. The browser may send the voice to its maker, so it only
 * recognises words when it promises to do that on the device, or when the host allows the online
 * service and the user asked for it for this rehearsal. When a source fails, no other takes over.
 *
 * @module coach/words
 */
import type { SpeechProvider, SpeechSound, SpokenPhrase } from 'ooxml-core/speech';

import { getSpeechRecognitionCtor, listenForCaptions } from '../render/presentation-subtitles';

export type WordSource = 'none' | 'device' | 'online' | 'provider';

/** `downloadable`: the browser first has to get the language from its maker. */
export type DeviceSpeech = 'available' | 'downloadable' | 'downloading' | 'unavailable';

interface DeviceRecognition {
	prototype: object;
	available?(options: { langs: string[]; processLocally: true }): Promise<DeviceSpeech>;
	install?(options: { langs: string[]; processLocally: true }): Promise<boolean>;
}

function deviceRecognition(): DeviceRecognition | undefined {
	const Recognition = getSpeechRecognitionCtor() as unknown as DeviceRecognition | null;
	return Recognition && 'processLocally' in Recognition.prototype ? Recognition : undefined;
}

/** Whether the browser recognises `language` without sending the voice anywhere. Asks no server. */
export async function deviceSpeech(language: string): Promise<DeviceSpeech> {
	const Recognition = deviceRecognition();
	try {
		const state = await Recognition?.available?.({ langs: [language], processLocally: true });
		if (state === 'available') return state;
		return (state && Recognition?.install && state) || 'unavailable';
	} catch {
		return 'unavailable';
	}
}

/** Lets the browser download `language` from its maker. Call it only when the user asked. */
export async function installDeviceSpeech(language: string): Promise<boolean> {
	try {
		const isDone = await deviceRecognition()?.install?.({
			langs: [language],
			processLocally: true,
		});
		return isDone === true && (await deviceSpeech(language)) === 'available';
	} catch {
		return false;
	}
}

/** Whether `provider` says that it knows `language` ("en" covers "en-GB"). */
export function knowsLanguage(provider: SpeechProvider, language: string): boolean {
	const tag = language.toLowerCase();
	return (
		provider.languages?.some((known) => `${tag}-`.startsWith(`${known.toLowerCase()}-`)) ?? true
	);
}

export interface WordListenerOptions {
	source: WordSource;
	language: string;
	provider: SpeechProvider | undefined;
	sound: SpeechSound;
	/** Time of the rehearsal, ms. */
	now(): number;
	onPhrase(phrase: SpokenPhrase): void;
	/** No more words come. */
	onFailure(): void;
}

/** Listens for words until the function it returns is called. */
export function listenForWords(options: WordListenerOptions): () => void {
	const { source, language, provider, sound, now, onPhrase, onFailure } = options;
	if (source === 'none') return () => undefined;
	if (source === 'provider') {
		const control = new AbortController();
		const { signal } = control;
		const isOn = (): boolean => !signal.aborted;
		// It gets the time from when it started to listen; a pause starts it again.
		const startedAt = now();
		const failed = (): void => {
			if (isOn()) onFailure();
		};
		void (async () => {
			await provider?.listen(sound, {
				language,
				signal,
				onPhrase: ({ text, startMs, endMs }) => {
					if (!isOn() || typeof text !== 'string') return;
					onPhrase({ text, startMs: startedAt + startMs, endMs: startedAt + endMs });
				},
			});
		})().then(failed, failed);
		return () => control.abort();
	}
	// The browser gives no times: a phrase starts with the first guess at it.
	let startedAt: number | undefined;
	return listenForCaptions({
		language,
		isOnDevice: source === 'device',
		givesWay: true,
		onCaption: () => (startedAt ??= now()),
		onPhrase(text) {
			const endMs = now();
			onPhrase({ text, startMs: startedAt ?? endMs, endMs });
			startedAt = undefined;
		},
		onFailure,
	});
}
