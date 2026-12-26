import { encodeWav } from '../render/effect-sound-wav-encoder';

/** Speech at this rate takes under 3 MB a minute. */
const SAMPLE_RATE = 24_000;

export interface RecordedWav {
	readonly file: File;
	readonly seconds: number;
	/** The loudest sample, 0 to 1. */
	readonly peak: number;
}

/**
 * What the browser recorded, as a WAV file: browsers record in formats that PowerPoint cannot play
 * (WebM), and which of the others they write differs. Null when there is no sound in it.
 */
export async function recordedWav(
	recorded: readonly Blob[],
	view: Window & typeof globalThis,
): Promise<RecordedWav | null> {
	const context = new view.OfflineAudioContext(1, 1, SAMPLE_RATE);
	const audio = await context.decodeAudioData(await new Blob([...recorded]).arrayBuffer());
	if (!audio.length) return null;
	const samples = audio.getChannelData(0).slice();
	for (let channel = 1; channel < audio.numberOfChannels; channel++)
		audio.getChannelData(channel).forEach((value, at) => (samples[at]! += value));
	if (audio.numberOfChannels > 1)
		samples.forEach((value, at) => (samples[at] = value / audio.numberOfChannels));
	const bytes = encodeWav(samples, audio.sampleRate);
	return {
		file: new File([bytes.slice().buffer], 'audio.wav', { type: 'audio/wav' }),
		seconds: samples.length / audio.sampleRate,
		peak: samples.reduce((loudest, value) => Math.max(loudest, Math.abs(value)), 0),
	};
}
