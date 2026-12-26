import { describe, expect, it } from 'vitest';

import { detectPitch } from './pitch';
import { createSoundAnalyzer } from './sound';
import { quiet, speak } from './test-support/voices';

const RATE = 16_000;
const lively = (time: number) => 150 * 2 ** (Math.sin(time * 2) / 2.5);
const flat = () => 120;

function analyze(...pieces: Float32Array[]) {
	const analyzer = createSoundAnalyzer(RATE);
	for (const piece of pieces) analyzer.push(piece);
	return analyzer;
}

describe('detectPitch', () => {
	it.each([70, 110, 150, 220, 380])('finds %s Hz', (hertz) => {
		const samples = Float32Array.from({ length: 400 }, (_, index) => {
			const phase = (2 * Math.PI * hertz * index) / 8000;
			return Math.sin(phase) + 0.6 * Math.sin(2 * phase);
		});
		const found = detectPitch(samples, 8000)!;
		expect(Math.abs(found - hertz) / hertz).toBeLessThan(0.02);
	});

	it('finds none in noise, silence or too short a piece', () => {
		expect(detectPitch(quiet(8000, 0.05, 0.5), 8000)).toBeUndefined();
		expect(detectPitch(new Float32Array(400), 8000)).toBeUndefined();
		expect(detectPitch(new Float32Array(100), 8000)).toBeUndefined();
	});
});

describe('createSoundAnalyzer', () => {
	it('counts the pauses between speech, not the silence around it', () => {
		const report = analyze(
			quiet(RATE, 2),
			speak(RATE, { seconds: 8, pitch: lively }),
			quiet(RATE, 1),
			speak(RATE, { seconds: 6, pitch: lively }),
			quiet(RATE, 4),
			speak(RATE, { seconds: 6, pitch: lively }),
			quiet(RATE, 5),
		).report();
		expect(report.durationMs).toBeCloseTo(32_000, -2);
		expect(report.speakingMs / 1000).toBeGreaterThan(19);
		expect(report.speakingMs / 1000).toBeLessThan(21);
		expect(report.pauses).toMatchObject({ isAvailable: true, count: 2, longCount: 1 });
		if (!report.pauses.isAvailable) throw new Error('Expected pauses');
		expect(Math.abs(report.pauses.longestMs - 4000)).toBeLessThan(200);
		expect(Math.abs(report.pauses.averageMs - 2500)).toBeLessThan(200);
	});

	it('gives the same numbers however the sound is cut and at other sample rates', () => {
		const whole = speak(RATE, { seconds: 30, pitch: lively });
		const report = analyze(quiet(RATE, 1), whole).report();
		const pieces = Array.from({ length: Math.ceil(whole.length / 733) }, (_, index) =>
			whole.subarray(index * 733, (index + 1) * 733),
		);
		expect(analyze(quiet(RATE, 1), ...pieces).report()).toEqual(report);
		for (const rate of [44_100, 48_000]) {
			const other = createSoundAnalyzer(rate);
			other.push(quiet(rate, 1));
			other.push(speak(rate, { seconds: 30, pitch: lively }));
			const { speakingMs, pitch } = other.report();
			expect(Math.abs(speakingMs - report.speakingMs)).toBeLessThan(500);
			if (!pitch.isAvailable || !report.pitch.isAvailable) throw new Error('Expected pitch');
			expect(pitch.semitones).toBeCloseTo(report.pitch.semitones, 0);
		}
	});

	it('tells a flat voice from a lively one', () => {
		const dull = analyze(quiet(RATE, 1), speak(RATE, { seconds: 50, pitch: flat }));
		expect(dull.isFlat).toBe(true);
		expect(dull.report().pitch).toMatchObject({ isAvailable: true, isFlat: true, flatShare: 1 });
		const moving = analyze(quiet(RATE, 1), speak(RATE, { seconds: 50, pitch: lively }));
		expect(moving.isFlat).toBe(false);
		expect(moving.report().pitch).toMatchObject({ isAvailable: true, isFlat: false, flatShare: 0 });
	});

	it.each([2, 3, 4, 5])('counts about %s syllables a second', (syllablesPerSecond) => {
		const { syllables } = analyze(
			quiet(RATE, 1),
			speak(RATE, { seconds: 20, pitch: lively, syllablesPerSecond }),
		).report();
		expect(Math.abs(syllables - 20 * syllablesPerSecond)).toBeLessThanOrEqual(
			2 * syllablesPerSecond,
		);
	});

	it('says when the voice is too quiet', () => {
		const loud = analyze(quiet(RATE, 1), speak(RATE, { seconds: 15, pitch: lively })).report();
		expect(loud.loudness).toMatchObject({ isAvailable: true, isQuiet: false });
		const low = analyze(
			quiet(RATE, 1, 0.0001),
			speak(RATE, { seconds: 15, pitch: lively, level: 0.012, noise: 0.0001 }),
		).report();
		expect(low.loudness).toMatchObject({ isAvailable: true, isQuiet: true });
	});

	it('takes steady noise and clicks for no speech', () => {
		const click = new Float32Array(RATE / 50).fill(0.5);
		const hum = analyze(quiet(RATE, 20, 0.05));
		expect(hum.isSpeaking).toBe(false);
		const clicks = analyze(quiet(RATE, 3), click, quiet(RATE, 3), click, quiet(RATE, 3)).report();
		expect(clicks).toMatchObject({ speakingMs: 0, syllables: 0 });
		expect(clicks.pauses).toEqual({ isAvailable: false, reason: 'noSound' });
		expect(clicks.pitch).toEqual({ isAvailable: false, reason: 'noSound' });
	});

	it('survives broken samples and refuses a rate too low for a voice', () => {
		const broken = new Float32Array(RATE).fill(Number.NaN);
		broken[7] = Infinity;
		const report = analyze(broken, speak(RATE, { seconds: 15, pitch: lively })).report();
		expect(Number.isFinite(report.speakingMs)).toBe(true);
		expect(report.speakingMs).toBeGreaterThan(14_000);
		expect(() => createSoundAnalyzer(4000)).toThrow(RangeError);
		expect(() => createSoundAnalyzer(Number.NaN)).toThrow(RangeError);
	});
});
