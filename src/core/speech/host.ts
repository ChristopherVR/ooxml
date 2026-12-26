/**
 * What a host decides about Rehearse with Coach: whether it is offered, where words are recognised
 * and what the voice is measured by. Without any of it the coach listens to the sound on the device,
 * and recognises words only where the browser does that on the device too.
 *
 * @module speech/host
 */
import type { SpokenPhrase } from './coach';
import type { CoachWording } from './languages';
import type { PaceTarget } from './types';

/** The microphone's sound of a rehearsal, for as long as it runs. */
export interface SpeechSound {
	readonly sampleRate: number;
	/** Mono samples from -1 to 1. A block is only valid during the call. Returns a function that ends it. */
	subscribe(listener: (samples: Float32Array) => void): () => void;
}

/** Speech recognition that the host runs or chooses. */
export interface SpeechProvider {
	/** Shown before a rehearsal starts, so that the person knows who gets their voice. */
	name: string;
	/** The languages it knows, as BCP 47 tags; omitted, any. */
	languages?: readonly string[];
	/**
	 * Called after the person started a rehearsal with it and allowed the microphone. It reports each
	 * finished phrase until `signal` aborts. When it fails, the rehearsal goes on with the sound only.
	 */
	listen(
		sound: SpeechSound,
		options: {
			language: string;
			signal: AbortSignal;
			onPhrase: (phrase: SpokenPhrase) => void;
		},
	): Promise<void>;
}

export interface CoachHostOptions {
	/** `false` removes Rehearse with Coach. Default `true`. */
	enabled?: boolean;
	speech?: SpeechProvider;
	/**
	 * Recognise words where the browser does that on the device, and offer to download the language
	 * for it from the maker of the browser when it is missing. `false` leaves only the sound and
	 * `speech`. Default `true`.
	 */
	allowsDeviceSpeech?: boolean;
	/**
	 * Also offer the browser's own online recognition, which sends the voice to the maker of the
	 * browser. The person is asked before every rehearsal; it is never remembered and never used in
	 * place of recognition on the device by itself. Default `false`.
	 */
	allowsOnlineSpeech?: boolean;
	/** Words per minute to aim for. A range that makes no sense is ignored. */
	pace?: PaceTarget;
	/** Added to the built-in filler words. */
	fillers?: readonly string[];
	/** Added to the built-in wording remarks. */
	wording?: readonly CoachWording[];
}

/** The host's own values come from its settings, so what is not usable is left out. */
export const usablePace = (pace: PaceTarget | undefined): PaceTarget | undefined =>
	Number.isFinite(pace?.min) && Number.isFinite(pace?.max) && pace!.min > 0 && pace!.max > pace!.min
		? pace
		: undefined;
export const usableList = <T>(list: readonly T[] | undefined): readonly T[] =>
	Array.isArray(list) ? list : [];
