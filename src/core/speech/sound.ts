/**
 * Measures a voice from the microphone's samples as they arrive: when someone speaks, the pauses,
 * how loud, how the pitch moves, and roughly how many syllables. Samples are dropped as soon as
 * they are measured; only the numbers stay.
 *
 * Syllables are counted as peaks of loudness in voiced sound with a dip between them, the idea of
 * de Jong and Wempe, "Praat script to detect syllable nuclei and measure speech rate
 * automatically" (2009). It miscounts fast or mumbled speech, so what follows from it is always
 * called an estimate.
 *
 * @module speech/sound
 */
import { detectPitch, semitonesOf } from './pitch';
import type { CoachPart, LoudnessReport, PauseReport, PitchReport } from './types';

const FRAME_MS = 25;
/** The rate the sound is thinned to: enough for the pitch and level of a voice. */
const WORK_RATE = 8000;
/** Two of the longest periods that are looked for, in frames. */
const PITCH_FRAMES = 2;
/** Speech stands this far out of the room's noise, dB. */
const SPEECH_OVER_NOISE = 10;
/** Quieter than this is never speech, dB below full scale. */
const SILENCE = -60;
/** The noise a room is taken to have at most, before it was heard, dB. */
const FIRST_NOISE = -45;
/** The quietest moment of this many seconds is the room's noise. */
const NOISE_SECONDS = 8;
/** Speech goes on through a gap shorter than this; a longer one is a pause, ms. */
const PAUSE_MS = 250;
export const LONG_PAUSE_MS = 3000;
/** A louder moment this short is a click or a cough, not speech, ms. */
const SHORTEST_SPEECH_MS = 100;
/** Pitch is judged over stretches of this much voiced sound. */
const PITCH_STRETCH_MS = 20_000;
/** A voice that moves less than this over a stretch sounds flat, semitones. */
export const FLAT_SEMITONES = 2;
const QUIET_LEVEL = -42;
const QUIET_OVER_NOISE = 12;
/** Least speech for a judgement, ms. */
const LEAST_SPEECH_MS = 10_000;
/** Two loudness peaks are two syllables when it dips this far between them, dB, and time passed. */
const SYLLABLE_DIP = 2;
const SYLLABLE_MS = 100;

const decibels = (power: number): number => 10 * Math.log10(Math.max(power, 1e-12));

function middle(values: readonly number[]): number {
	const sorted = [...values].sort((a, b) => a - b);
	return sorted[Math.floor(sorted.length / 2)] ?? 0;
}

/** Counts of whole decibels, so a long rehearsal takes no more memory than a short one. */
class LevelCounts {
	private readonly counts = new Map<number, number>();
	private total = 0;
	add(level: number): void {
		const key = Math.round(level);
		this.counts.set(key, (this.counts.get(key) ?? 0) + 1);
		this.total += 1;
	}
	/** The level that `share` of all frames stay at or under. */
	quantile(share: number): number {
		let seen = 0;
		for (const [level, count] of [...this.counts].sort(([a], [b]) => a - b)) {
			seen += count;
			if (seen >= this.total * share) return level;
		}
		return -Infinity;
	}
}

export interface SoundReport {
	durationMs: number;
	speakingMs: number;
	syllables: number;
	pauses: CoachPart<PauseReport>;
	pitch: CoachPart<PitchReport>;
	loudness: CoachPart<LoudnessReport>;
}

export interface SoundAnalyzer {
	/** Mono samples, -1 to 1, in order. Pieces of any length. */
	push(samples: Float32Array): void;
	/** Whether someone is speaking now. */
	readonly isSpeaking: boolean;
	/** Whether the voice hardly moved over the last stretch; `undefined` before the first one. */
	readonly isFlat: boolean | undefined;
	report(): SoundReport;
}

/** Start measuring sound of `sampleRate` samples a second. */
export function createSoundAnalyzer(sampleRate: number): SoundAnalyzer {
	if (!(sampleRate >= WORK_RATE && sampleRate <= 384_000)) {
		throw new RangeError(`Cannot measure speech at ${sampleRate} samples a second`);
	}
	const thinning = Math.floor(sampleRate / WORK_RATE);
	const rate = sampleRate / thinning;
	const frameLength = Math.round((rate * FRAME_MS) / 1000);
	const frameMs = (frameLength / rate) * 1000;
	const recent = new Float32Array(frameLength * PITCH_FRAMES);
	let filled = 0;
	let sum = 0;
	let summed = 0;

	let frames = 0;
	const quietest: number[] = [];
	const levels = new LevelCounts();
	const noises = new LevelCounts();

	let speakingMs = 0;
	/** The stretch of loud frames that is speech once it is long enough. */
	let loudMs = 0;
	let silentMs = 0;
	let isSpeaking = false;
	let hasSpoken = false;
	const pauses = { count: 0, total: 0, longest: 0, long: 0 };

	let stretch: number[] = [];
	const spreads: number[] = [];
	let flat = 0;

	let syllables = 0;
	let peak = -Infinity;
	let dip = Infinity;
	let sincePeak = Infinity;
	let isPeakCounted = true;

	function noiseLevel(level: number): number {
		const second = Math.floor((frames * frameMs) / 1000);
		const slot = second % NOISE_SECONDS;
		const isNew = Math.floor(((frames - 1) * frameMs) / 1000) !== second;
		quietest[slot] = isNew ? level : Math.min(quietest[slot] ?? level, level);
		const heard = Math.min(...quietest.filter((value) => value !== undefined));
		return second < NOISE_SECONDS ? Math.min(FIRST_NOISE, heard) : heard;
	}

	function countSyllable(level: number, isVoiced: boolean): void {
		sincePeak += frameMs;
		if (level > peak) {
			// Rising again after a dip: the peak before it is done.
			if (isPeakCounted && level - dip >= SYLLABLE_DIP) isPeakCounted = false;
			if (!isPeakCounted || level - dip >= SYLLABLE_DIP) peak = level;
			dip = Math.min(dip, level);
			return;
		}
		dip = Math.min(dip, level);
		if (!isPeakCounted && peak - level >= SYLLABLE_DIP) {
			if (isVoiced && sincePeak >= SYLLABLE_MS) {
				syllables += 1;
				sincePeak = 0;
			}
			isPeakCounted = true;
			dip = level;
			peak = level;
		} else if (isPeakCounted) peak = level;
	}

	function hearPitch(): void {
		const hertz = detectPitch(recent, rate);
		if (hertz === undefined) return;
		stretch.push(semitonesOf(hertz));
		if (stretch.length * frameMs * PITCH_FRAMES < PITCH_STRETCH_MS) return;
		const center = middle(stretch);
		// Half and double the pitch are the usual mistakes of any detector: leave them out.
		const near = stretch.filter((value) => Math.abs(value - center) < 9);
		const mean = near.reduce((total, value) => total + value, 0) / near.length;
		const spread = Math.sqrt(
			near.reduce((total, value) => total + (value - mean) ** 2, 0) / near.length,
		);
		spreads.push(spread);
		if (spread < FLAT_SEMITONES) flat += 1;
		stretch = [];
	}

	function endSilence(): void {
		if (hasSpoken && silentMs >= PAUSE_MS) {
			pauses.count += 1;
			pauses.total += silentMs;
			pauses.longest = Math.max(pauses.longest, silentMs);
			if (silentMs >= LONG_PAUSE_MS) pauses.long += 1;
		} else if (hasSpoken) speakingMs += silentMs;
		silentMs = 0;
	}

	function measure(frame: Float32Array): void {
		let mean = 0;
		for (const sample of frame) mean += sample;
		mean /= frame.length;
		let power = 0;
		for (const sample of frame) power += (sample - mean) ** 2;
		const level = decibels(power / frame.length);
		frames += 1;
		const noise = noiseLevel(level);
		const isLoud = level > SILENCE && level > noise + SPEECH_OVER_NOISE;
		if (!isLoud) {
			if (loudMs > 0 && !isSpeaking) silentMs += loudMs;
			loudMs = 0;
			silentMs += frameMs;
			if (silentMs >= PAUSE_MS) isSpeaking = false;
			noises.add(noise);
			countSyllable(level, false);
			return;
		}
		loudMs += frameMs;
		if (!isSpeaking && loudMs >= SHORTEST_SPEECH_MS) {
			endSilence();
			speakingMs += loudMs - frameMs;
			isSpeaking = true;
			hasSpoken = true;
		}
		if (isSpeaking) {
			if (silentMs > 0) endSilence();
			speakingMs += frameMs;
			levels.add(level);
		}
		if (frames % PITCH_FRAMES === 0) hearPitch();
		countSyllable(level, true);
	}

	return {
		push(samples) {
			for (const sample of samples) {
				// A broken driver's sample must not spoil every number after it.
				sum += Number.isFinite(sample) ? Math.max(-1, Math.min(1, sample)) : 0;
				summed += 1;
				if (summed < thinning) continue;
				recent[recent.length - frameLength + filled] = sum / thinning;
				sum = 0;
				summed = 0;
				filled += 1;
				if (filled < frameLength) continue;
				measure(recent.subarray(recent.length - frameLength));
				recent.copyWithin(0, frameLength);
				filled = 0;
			}
		},
		get isSpeaking() {
			return isSpeaking;
		},
		get isFlat() {
			const last = spreads.at(-1);
			return last === undefined ? undefined : last < FLAT_SEMITONES;
		},
		report() {
			const durationMs = frames * frameMs;
			const isShort = speakingMs < LEAST_SPEECH_MS;
			const level = levels.quantile(0.5);
			// While someone speaks without a break the noise level drifts up: take its low end.
			const overNoise = level - noises.quantile(0.1);
			// Nobody spoke, or the microphone gave nothing: speaking longer would not help.
			const tooShort = {
				isAvailable: false,
				reason: speakingMs > 0 ? 'tooShort' : 'noSound',
			} as const;
			return {
				durationMs,
				speakingMs,
				syllables,
				pauses: isShort
					? tooShort
					: {
							isAvailable: true,
							count: pauses.count,
							averageMs: pauses.count > 0 ? Math.round(pauses.total / pauses.count) : 0,
							longestMs: Math.round(pauses.longest),
							longCount: pauses.long,
							speakingShare: speakingMs / durationMs,
						},
				pitch:
					spreads.length === 0
						? tooShort
						: {
								isAvailable: true,
								semitones: middle(spreads),
								flatShare: flat / spreads.length,
								isFlat: flat * 2 > spreads.length,
							},
				loudness: isShort
					? tooShort
					: {
							isAvailable: true,
							level,
							overNoise: Number.isFinite(overNoise) ? overNoise : 0,
							isQuiet: level < QUIET_LEVEL || overNoise < QUIET_OVER_NOISE,
						},
			};
		},
	};
}
