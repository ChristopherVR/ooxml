/** Office's "Provide feedback with sound": short tones made in the page, so nothing is downloaded. */
import type { SoundScheme } from './accessibility-preferences';

/** `done`: a command finished (a save). `problem`: it could not. */
export type FeedbackCue = 'done' | 'problem';

const TONES: Record<SoundScheme, { type: OscillatorType } & Record<FeedbackCue, number>> = {
	modern: { type: 'sine', done: 880, problem: 330 },
	classic: { type: 'square', done: 660, problem: 220 },
};
const SECONDS = 0.15;

export function playFeedbackTone(scheme: SoundScheme, cue: FeedbackCue = 'done'): void {
	const Context = globalThis.AudioContext;
	if (!Context) return;
	try {
		const context = new Context();
		const oscillator = context.createOscillator();
		const gain = context.createGain();
		const tone = TONES[scheme];
		oscillator.type = tone.type;
		oscillator.frequency.value = tone[cue];
		gain.gain.setValueAtTime(0.04, context.currentTime);
		gain.gain.exponentialRampToValueAtTime(0.0001, context.currentTime + SECONDS);
		oscillator.connect(gain).connect(context.destination);
		oscillator.onended = () => void context.close();
		oscillator.start();
		oscillator.stop(context.currentTime + SECONDS + 0.01);
	} catch {
		// No audio device, or the browser's autoplay policy: the editor stays silent.
	}
}
