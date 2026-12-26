/** A browser with a microphone and speech recognition that tests speak through. */
import { vi } from 'vitest';

import type { SpeechRecognitionEventLite } from '../render/presentation-subtitles';

export interface FakeSound {
	/** The browser's answer to the question about the microphone. */
	getUserMedia: ReturnType<typeof vi.fn>;
	track: EventTarget & { enabled: boolean; stop: ReturnType<typeof vi.fn> };
	/** Moves the sound on by `seconds` in which every sample is `level`. */
	play(seconds: number, level: number): void;
	isClosed(): boolean;
}

/** Replaces what `view` has; undo with `vi.unstubAllGlobals()`. */
export function fakeSound(): FakeSound {
	const track = Object.assign(new EventTarget(), { enabled: true, stop: vi.fn() });
	const now = { time: 0, level: 0, state: 'running' };
	class FakeContext {
		sampleRate = 16_000;
		get currentTime(): number {
			return now.time;
		}
		get state(): string {
			return now.state;
		}
		createAnalyser() {
			return { fftSize: 0, getFloatTimeDomainData: (data: Float32Array) => data.fill(now.level) };
		}
		createMediaStreamSource() {
			return { connect: () => undefined };
		}
		async resume(): Promise<void> {}
		async close(): Promise<void> {
			now.state = 'closed';
		}
	}
	const getUserMedia = vi.fn(async () => ({
		getTracks: () => [track],
		getAudioTracks: () => [track],
	}));
	vi.stubGlobal('AudioContext', FakeContext);
	vi.stubGlobal('navigator', { mediaDevices: { getUserMedia }, languages: ['en-US'] });
	return {
		getUserMedia,
		track,
		play(seconds, level) {
			now.time += seconds;
			now.level = level;
		},
		isClosed: () => now.state === 'closed',
	};
}

export interface FakeRecognition {
	/** Every recogniser that was made, the newest last. */
	made: Array<{ processLocally?: boolean; lang: string; isOn: boolean }>;
	guess(text: string): void;
	say(text: string): void;
	fail(error: string): void;
	available: ReturnType<typeof vi.fn>;
	install: ReturnType<typeof vi.fn>;
}

/** `isLocal`: the browser can promise to recognise on the device. */
export function fakeRecognition(isLocal: boolean): FakeRecognition {
	class Recognition extends EventTarget {
		static available = vi.fn(async () => 'available');
		static install = vi.fn(async () => true);
		lang = '';
		isOn = false;
		onresult: ((event: SpeechRecognitionEventLite) => void) | null = null;
		onerror: ((event: Event) => void) | null = null;
		onend: (() => void) | null = null;
		constructor() {
			super();
			made.push(this);
		}
		start(): void {
			this.isOn = true;
		}
		abort(): void {
			this.isOn = false;
		}
	}
	const made: Recognition[] = [];
	if (isLocal) {
		Object.defineProperty(Recognition.prototype, 'processLocally', {
			value: false,
			writable: true,
		});
	}
	vi.stubGlobal('SpeechRecognition', Recognition);
	const hear = (transcript: string, isFinal: boolean): void =>
		made.at(-1)?.onresult?.({
			resultIndex: 0,
			results: { length: 1, 0: { isFinal, length: 1, 0: { transcript, confidence: 1 } } },
		} as SpeechRecognitionEventLite);
	return {
		made,
		guess: (text) => hear(text, false),
		say: (text) => hear(text, true),
		fail: (error) => made.at(-1)?.onerror?.(Object.assign(new Event('error'), { error })),
		available: Recognition.available,
		install: Recognition.install,
	};
}
