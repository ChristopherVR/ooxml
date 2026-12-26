export interface SpeechAlternative {
	readonly transcript: string;
	readonly confidence: number;
}

export interface SpeechResult {
	readonly isFinal: boolean;
	readonly length: number;
	readonly [index: number]: SpeechAlternative;
}

export interface SpeechResultList {
	readonly length: number;
	readonly [index: number]: SpeechResult;
}

export interface SpeechRecognitionEventLite {
	readonly resultIndex: number;
	readonly results: SpeechResultList;
}

export interface SpeechRecognitionLite extends EventTarget {
	continuous: boolean;
	interimResults: boolean;
	lang: string;
	onresult: ((event: SpeechRecognitionEventLite) => void) | null;
	onerror: ((event: Event) => void) | null;
	onend: (() => void) | null;
	start(): void;
	stop(): void;
	/** Ends it without a last result. */
	abort?(): void;
}

export type SpeechRecognitionCtor = new () => SpeechRecognitionLite;
/** `blocked`: the browser refuses the microphone, or there is none. */
export type SpeechSupportState = 'unknown' | 'supported' | 'unsupported' | 'blocked';

export function mergeCaptionResults(resultIndex: number, results: SpeechResultList): string {
	let finalText = '';
	let interimText = '';
	for (let index = resultIndex; index < results.length; index++) {
		const result = results[index];
		const fragment = result?.[0]?.transcript ?? '';
		if (result?.isFinal) {
			finalText += fragment;
		} else {
			interimText += fragment;
		}
	}
	return `${finalText} ${interimText}`.trim();
}

export function getSpeechRecognitionCtor(): SpeechRecognitionCtor | null {
	const source = globalThis as Record<string, unknown>;
	return (source['SpeechRecognition'] ??
		source['webkitSpeechRecognition'] ??
		null) as SpeechRecognitionCtor | null;
}

/** What ends the listening for good: starting again would only ask or fail again. */
const FATAL: Readonly<Record<string, 'unsupported' | 'blocked'>> = {
	'not-allowed': 'blocked',
	'service-not-allowed': 'blocked',
	'audio-capture': 'blocked',
	'language-not-supported': 'unsupported',
};
/** A session that ends sooner did not hear anything: the next one waits. */
const SHORT_MS = 1000;
const MAX_PAUSE_MS = 8000;

export interface CaptionListenerOptions {
	/** BCP 47, as {@link subtitleRecognitionLanguage} gives it. */
	language: string;
	/** What was heard, whenever it changes. */
	onCaption(caption: string): void;
	/** The browser cannot listen, now or any more: nothing starts again by itself. */
	onFailure(state: 'unsupported' | 'blocked'): void;
	/** Defaults to the speech recognition of the browser. */
	Recognition?: SpeechRecognitionCtor | null;
}

/**
 * Live captions: listens until the function it returns is called, in every binding. A browser ends
 * the listening by itself after a silence, and it starts again then. After the returned function
 * was called nothing starts again and no caption arrives any more, not even a late one.
 */
export function listenForCaptions(options: CaptionListenerOptions): () => void {
	const { Recognition = getSpeechRecognitionCtor() } = options;
	if (!Recognition) {
		options.onFailure('unsupported');
		return () => undefined;
	}
	const recognition = new Recognition();
	let isListening = true;
	let startedAt = Date.now();
	let pauseMs = 0;
	let timer: ReturnType<typeof setTimeout> | undefined;

	const stop = (): void => {
		if (!isListening) {
			return;
		}
		isListening = false;
		clearTimeout(timer);
		recognition.onresult = recognition.onerror = recognition.onend = null;
		if (recognition.abort) {
			recognition.abort();
		} else {
			recognition.stop();
		}
	};
	const fail = (state: 'unsupported' | 'blocked'): void => {
		if (isListening) {
			stop();
			options.onFailure(state);
		}
	};
	const again = (): void => {
		if (!isListening) {
			return;
		}
		// Offline, say, every session ends at once.
		pauseMs = Date.now() - startedAt < SHORT_MS ? Math.min(pauseMs * 2 || 250, MAX_PAUSE_MS) : 0;
		if (pauseMs) {
			timer = setTimeout(start, pauseMs);
		} else {
			start();
		}
	};
	const start = (): void => {
		startedAt = Date.now();
		try {
			recognition.start();
		} catch {
			// The browser decides how soon it may start again.
			again();
		}
	};

	recognition.continuous = true;
	recognition.interimResults = true;
	recognition.lang = options.language;
	recognition.onresult = (event) => {
		const caption = mergeCaptionResults(event.resultIndex, event.results);
		if (caption && isListening) {
			options.onCaption(caption);
		}
	};
	recognition.onerror = (event) => {
		const state = FATAL[String((event as { error?: unknown } | undefined)?.error)];
		if (state) {
			fail(state);
		}
	};
	recognition.onend = again;
	try {
		recognition.start();
	} catch {
		fail('unsupported');
	}
	return stop;
}

export function captionDisplayText(
	supportState: SpeechSupportState,
	captionText: string,
	fallbackNotSupported: string,
	fallbackListening: string,
	fallbackBlocked = fallbackNotSupported,
): string {
	if (supportState === 'unsupported') {
		return fallbackNotSupported;
	}
	if (supportState === 'blocked') {
		return fallbackBlocked;
	}
	return captionText.length > 0 ? captionText : fallbackListening;
}

/** Where the caption bar floats: above the show toolbar, and over the slide side of Presenter View. */
export interface CaptionBarPlacement {
	bottom: string;
	left: string;
	maxWidth: string;
}

/** The caption bar is centred on `left`. In Presenter View it must leave the notes free. */
export function captionBarPlacement(isPresenterView = false): CaptionBarPlacement {
	return isPresenterView
		? { bottom: '88px', left: '35%', maxWidth: '60%' }
		: { bottom: '88px', left: '50%', maxWidth: '80%' };
}
