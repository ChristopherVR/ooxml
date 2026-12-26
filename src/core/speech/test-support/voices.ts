/** Made-up voices for the speech tests: a buzz with harmonics in syllables, over a quiet room. */

export interface Voice {
	seconds: number;
	/** Pitch at a moment, Hz. */
	pitch: (seconds: number) => number;
	syllablesPerSecond?: number;
	level?: number;
	noise?: number;
}

/** Repeatable noise. */
function randomizer(): () => number {
	let seed = 12_345;
	return () => {
		seed = (seed * 48_271) % 2_147_483_647;
		return (seed / 2_147_483_647) * 2 - 1;
	};
}

export function speak(sampleRate: number, voice: Voice): Float32Array {
	const { seconds, pitch, syllablesPerSecond = 4, level = 0.2, noise = 0.0005 } = voice;
	const random = randomizer();
	const samples = new Float32Array(Math.round(seconds * sampleRate));
	let phase = 0;
	for (let index = 0; index < samples.length; index += 1) {
		const time = index / sampleRate;
		phase += (2 * Math.PI * pitch(time)) / sampleRate;
		const envelope = 0.15 + 0.85 * Math.sin(Math.PI * time * syllablesPerSecond) ** 2;
		const buzz = Math.sin(phase) + 0.5 * Math.sin(2 * phase) + 0.25 * Math.sin(3 * phase);
		samples[index] = level * envelope * buzz * 0.5 + noise * random();
	}
	return samples;
}

export function quiet(sampleRate: number, seconds: number, noise = 0.0005): Float32Array {
	const random = randomizer();
	return Float32Array.from({ length: Math.round(seconds * sampleRate) }, () => noise * random());
}
