/**
 * The microphone while a slide show runs, for a rehearsal with the coach and for a narration: its
 * sound as blocks of samples, which are gone after the listeners measured them. Only a narration
 * takes the stream itself and records it.
 *
 * @module coach/microphone
 */
import type { SpeechSound } from 'ooxml-core/speech';

/** Samples the browser keeps for us, about 0.7 s: later blocks still join when a timer is late. */
const KEPT_SAMPLES = 32_768;
const BLOCK_MS = 100;

/** Named as the texts that tell of it. */
export type MicrophoneFailure = 'denied' | 'noMicrophone' | 'unsupported';

export interface Microphone extends SpeechSound {
	/** For a recorder; `stop` ends it too. */
	readonly stream: MediaStream;
	/** Gives silence while the speaker takes a break. */
	mute(isMuted: boolean): void;
	/** Lets go of the microphone. Once is enough, more often does no harm. */
	stop(): void;
	/** Called when the microphone goes away by itself, unplugged for one. */
	onLost: (() => void) | undefined;
}

/** A level the browser evens out would say nothing about the speaker. */
const MEASURED: MediaTrackConstraints = { autoGainControl: false };

/** Asks for the microphone. Call it only after the user started a rehearsal or a recording. */
export async function openMicrophone(
	view: Window & typeof globalThis,
	audio: MediaTrackConstraints = MEASURED,
): Promise<Microphone | MicrophoneFailure> {
	const devices = view.navigator.mediaDevices as MediaDevices | undefined;
	if (!devices?.getUserMedia || !view.AudioContext) return 'unsupported';
	let stream: MediaStream;
	try {
		stream = await devices.getUserMedia({ audio });
	} catch (error) {
		const name = (error as { name?: unknown } | undefined)?.name;
		return name === 'NotAllowedError' || name === 'SecurityError' ? 'denied' : 'noMicrophone';
	}
	const letGo = (): void => stream.getTracks().forEach((track) => track.stop());
	let context: AudioContext | undefined;
	try {
		context = new view.AudioContext();
		return listenTo(stream, context, letGo);
	} catch {
		letGo();
		void context?.close();
		return 'unsupported';
	}
}

function listenTo(stream: MediaStream, context: AudioContext, letGo: () => void): Microphone {
	const { sampleRate } = context;
	const analyser = context.createAnalyser();
	analyser.fftSize = KEPT_SAMPLES;
	context.createMediaStreamSource(stream).connect(analyser);
	void context.resume();
	const samples = new Float32Array(KEPT_SAMPLES);
	const listeners = new Set<(samples: Float32Array) => void>();
	let heardAt = context.currentTime;
	let isStopped = false;
	const timer = setInterval(() => {
		const now = context.currentTime;
		const count = Math.min(KEPT_SAMPLES, Math.round((now - heardAt) * sampleRate));
		if (count <= 0) return;
		heardAt = now;
		analyser.getFloatTimeDomainData(samples);
		const block = samples.subarray(KEPT_SAMPLES - count);
		listeners.forEach((listen) => listen(block));
	}, BLOCK_MS);
	const microphone: Microphone = {
		stream,
		sampleRate,
		onLost: undefined,
		subscribe(listener) {
			listeners.add(listener);
			return () => void listeners.delete(listener);
		},
		mute(isMuted) {
			for (const track of stream.getAudioTracks()) track.enabled = !isMuted;
		},
		stop() {
			clearInterval(timer);
			listeners.clear();
			microphone.onLost = undefined;
			letGo();
			if (!isStopped) void context.close();
			isStopped = true;
		},
	};
	stream.getAudioTracks()[0]?.addEventListener('ended', () => {
		clearInterval(timer);
		microphone.onLost?.();
	});
	return microphone;
}
