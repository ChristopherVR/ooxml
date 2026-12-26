/**
 * The pitch of a short piece of sound, by the YIN method (de Cheveigne and Kawahara, "YIN, a
 * fundamental frequency estimator for speech and music", 2002): the lag at which the sound
 * repeats itself best.
 *
 * @module speech/pitch
 */

/** The range of speaking voices, Hz. */
export const MIN_PITCH = 60;
export const MAX_PITCH = 400;
/** A repeat this poor or worse is no voiced sound. */
const THRESHOLD = 0.15;

/** Pitch in Hz, or `undefined` when the piece is not voiced. Needs two of the longest periods. */
export function detectPitch(samples: Float32Array, sampleRate: number): number | undefined {
	const longest = Math.ceil(sampleRate / MIN_PITCH);
	const shortest = Math.max(2, Math.floor(sampleRate / MAX_PITCH));
	const span = samples.length - longest;
	if (span < longest) return undefined;
	const measure = new Float32Array(longest + 1);
	let total = 0;
	for (let lag = 1; lag <= longest; lag += 1) {
		let difference = 0;
		for (let index = 0; index < span; index += 1) {
			const step = samples[index]! - samples[index + lag]!;
			difference += step * step;
		}
		total += difference;
		measure[lag] = total > 0 ? (difference * lag) / total : 1;
	}
	for (let lag = shortest; lag < longest; lag += 1) {
		if (measure[lag]! >= THRESHOLD) continue;
		while (lag + 1 < longest && measure[lag + 1]! < measure[lag]!) lag += 1;
		// The true period lies between two samples: take the lowest point of a parabola.
		const before = measure[lag - 1]!;
		const at = measure[lag]!;
		const after = measure[lag + 1]!;
		const bend = before - 2 * at + after;
		return sampleRate / (lag + (bend > 0 ? (before - after) / (2 * bend) : 0));
	}
	return undefined;
}

/** Distance from 55 Hz in semitones, so that equal steps sound equal. */
export const semitonesOf = (hertz: number): number => 12 * Math.log2(hertz / 55);
