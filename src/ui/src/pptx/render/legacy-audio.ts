import { encodeWav } from './effect-sound-wav-encoder';

/** Decode local audio only, without playing it or opening an output device. */
export async function legacyPresentationAudio(
	bytes: Uint8Array,
	maxBytes: number,
): Promise<Uint8Array | undefined> {
	if (typeof OfflineAudioContext === 'undefined' || bytes.length > 16 * 1024 * 1024)
		return undefined;
	const context = new OfflineAudioContext(2, 1, 44100);
	const audio = await context.decodeAudioData(new Uint8Array(bytes).buffer);
	if (audio.numberOfChannels < 1 || audio.numberOfChannels > 2) return undefined;
	if (44 + audio.length * audio.numberOfChannels * 2 > maxBytes) return undefined;
	return encodeWav(
		audio.getChannelData(0),
		audio.sampleRate,
		audio.numberOfChannels === 2 ? audio.getChannelData(1) : undefined,
	);
}
