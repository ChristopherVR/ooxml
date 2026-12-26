import { describe, expect, it } from 'vitest';

import { createCoachSession, type CoachOptions, type CoachSession } from './coach';
import { coachLanguage } from './languages';
import { createSoundAnalyzer } from './sound';
import { quiet, speak } from './test-support/voices';
import { placesOf, wordSplitter } from './words';

const start = (options: Partial<CoachOptions> = {}) =>
	createCoachSession({ language: 'en-US', hasRecognition: true, ...options });

/** Plain words, all different, so that they trigger nothing. */
const neutral = (count: number, from = 0) =>
	Array.from({ length: count }, (_, index) => {
		const number = from + index;
		return `w${String.fromCharCode(97 + (number % 26), 97 + (Math.floor(number / 26) % 26))}z`;
	}).join(' ');

/** Say `perMinute` neutral words a minute from `fromMs` on, five seconds to a phrase. */
function talk(session: CoachSession, perMinute: number, seconds: number, fromMs = 0): void {
	for (let at = 0; at < seconds; at += 5) {
		const text = neutral(Math.round(perMinute / 12), at * 7);
		session.hear({ text, startMs: fromMs + at * 1000, endMs: fromMs + at * 1000 + 5000 });
	}
}

function part<T extends { isAvailable: boolean }>(value: T): Extract<T, { isAvailable: true }> {
	if (!value.isAvailable) throw new Error(JSON.stringify(value));
	return value as Extract<T, { isAvailable: true }>;
}

describe('pace', () => {
	it.each([
		[84, 'slow'],
		[132, 'good'],
		[204, 'fast'],
	])('calls %s words a minute %s', (perMinute, verdict) => {
		const session = start();
		talk(session, perMinute, 120);
		const pace = part(session.report(120_000).pace);
		expect(pace).toMatchObject({ wordsPerMinute: perMinute, verdict, isEstimated: false });
		expect(pace.timeline).toEqual([
			{ startMs: 0, wordsPerMinute: perMinute },
			{ startMs: 60_000, wordsPerMinute: perMinute },
		]);
	});

	it('leaves out long pauses and counts short ones', () => {
		const session = start();
		for (const startMs of [0, 11_000, 31_000]) {
			session.hear({ text: neutral(20, startMs / 100), startMs, endMs: startMs + 10_000 });
		}
		// 30 s of speech and one second between the first two; ten seconds of silence do not count.
		expect(part(session.report(41_000).pace).wordsPerMinute).toBe(Math.round((60 / 31) * 60));
	});

	it('takes phrases with rough times', () => {
		const session = start();
		talk(session, 120, 60);
		session.hear({ text: neutral(10, 900), startMs: 30_000, endMs: 20_000 });
		session.hear({ text: neutral(10, 950), startMs: Number.NaN, endMs: 70_000 });
		expect(part(session.report(60_000).pace).wordsPerMinute).toBe(130);
	});

	it('is estimated from the sound without recognition, in English only', () => {
		const rate = 16_000;
		const sound = createSoundAnalyzer(rate);
		sound.push(quiet(rate, 1));
		sound.push(speak(rate, { seconds: 40, pitch: () => 130, syllablesPerSecond: 3.3 }));
		const pace = part(start({ hasRecognition: false, sound }).report(41_000).pace);
		expect(pace.isEstimated).toBe(true);
		expect(Math.abs(pace.wordsPerMinute - 132)).toBeLessThan(15);
		// German has a word list, so that is not what is missing; Japanese has none.
		for (const [language, reason] of [
			['de', 'noRecognition'],
			['ja', 'language'],
		] as const) {
			expect(start({ hasRecognition: false, sound, language }).report(41_000).pace).toEqual({
				isAvailable: false,
				reason,
			});
		}
	});

	it('is not estimated from music or from silence', () => {
		const rate = 16_000;
		const tones = createSoundAnalyzer(rate);
		const tone = Float32Array.from({ length: rate * 2 }, (_, index) =>
			index < rate * 1.4 ? 0.3 * Math.sin((2 * Math.PI * 160 * index) / rate) : 0,
		);
		for (let round = 0; round < 30; round += 1) tones.push(tone);
		expect(start({ hasRecognition: false, sound: tones }).report(60_000).pace).toEqual({
			isAvailable: false,
			reason: 'noRecognition',
		});
		const silence = createSoundAnalyzer(rate);
		silence.push(new Float32Array(rate * 60));
		for (const hasRecognition of [true, false]) {
			const report = start({ hasRecognition, sound: silence }).report(60_000);
			for (const name of ['pauses', 'pitch', 'loudness'] as const) {
				expect(report[name]).toEqual({ isAvailable: false, reason: 'noSound' });
			}
			if (!hasRecognition) expect(report.pace).toMatchObject({ reason: 'noSound' });
			else expect(report.fillers).toMatchObject({ reason: 'noSound' });
		}
	});

	it('is right for a browser that gives finished phrases without a start', () => {
		const session = start();
		for (let at = 3500; at <= 140_000; at += 3500) {
			session.hear({ text: neutral(8, at / 100), startMs: at, endMs: at });
		}
		const pace = part(session.report(140_000).pace);
		expect(Math.abs(pace.wordsPerMinute - 137)).toBeLessThan(3);
	});

	it.each([
		{ min: Number.NaN, max: 150 },
		{ min: 0, max: 0 },
		{ min: 160, max: 100 },
		{ min: 'fast', max: null },
	])('ignores the host range %o', (range) => {
		const session = start({ pace: range as unknown as { min: number; max: number } });
		talk(session, 132, 60);
		expect(part(session.report(60_000).pace).target).toEqual({ min: 100, max: 165 });
	});
});

describe('recognition that fails', () => {
	const rate = 16_000;
	const heard = (seconds: number) => {
		const sound = createSoundAnalyzer(rate);
		sound.push(quiet(rate, 1));
		sound.push(speak(rate, { seconds, pitch: () => 130, syllablesPerSecond: 3.3 }));
		return start({ sound }).report((seconds + 1) * 1000);
	};

	it('leaves what the sound says, and does not call the speech too short', () => {
		const report = heard(40);
		expect(part(report.pace).isEstimated).toBe(true);
		for (const { isAvailable, ...rest } of [report.fillers, report.repeats, report.wording]) {
			expect({ isAvailable, ...rest }).toEqual({ isAvailable: false, reason: 'noRecognition' });
		}
	});

	it('says when words were recognized for only part of the talk', () => {
		const sound = createSoundAnalyzer(rate);
		sound.push(quiet(rate, 1));
		sound.push(speak(rate, { seconds: 120, pitch: () => 130, syllablesPerSecond: 3.3 }));
		const session = start({ sound });
		talk(session, 120, 5);
		const few = session.report(121_000);
		expect(few.fillers).toEqual({ isAvailable: false, reason: 'noRecognition' });
		expect(few.isPartlyRecognized).toBe(false);
		talk(session, 120, 30, 5000);
		const part30 = session.report(121_000);
		expect(part30.fillers.isAvailable).toBe(true);
		expect(part30.isPartlyRecognized).toBe(true);
		talk(session, 120, 80, 35_000);
		expect(session.report(121_000).isPartlyRecognized).toBe(false);
	});

	it('is not blamed when hardly anything was said', () => {
		expect(heard(2).pace).toEqual({ isAvailable: false, reason: 'tooShort' });
	});
});

describe('words', () => {
	it('takes the double article of a German clause as meant', () => {
		const session = start({ language: 'de-DE' });
		talk(session, 120, 60);
		session.hear({ text: 'die die das das sagen und und', startMs: 60_000, endMs: 63_000 });
		expect(part(session.report(63_000).repeats).stumbles).toEqual([{ word: 'und', count: 1 }]);
	});

	it('counts fillers, also across two phrases', () => {
		const session = start({ fillers: ['at the end of the day', 'Um'] });
		talk(session, 120, 30);
		session.hear({ text: 'Um, we grew, you', startMs: 30_000, endMs: 32_000 });
		session.hear({ text: 'know, basically. Um, yes.', startMs: 32_000, endMs: 34_000 });
		session.hear({ text: 'At the end of the day it works', startMs: 34_000, endMs: 36_000 });
		const fillers = part(session.report(36_000).fillers);
		expect(fillers.total).toBe(5);
		expect(fillers.words).toEqual([
			{ word: 'um', count: 2 },
			{ word: 'at the end of the day', count: 1 },
			{ word: 'basically', count: 1 },
			{ word: 'you know', count: 1 },
		]);
		expect(fillers.perMinute).toBeCloseTo(5 / 0.6, 5);
	});

	it('leaves phrases alone that only look like fillers or slips', () => {
		const session = start();
		talk(session, 120, 60);
		session.hear({ text: 'What kind of car do you know', startMs: 60_000, endMs: 63_000 });
		session.hear({ text: 'We know it', startMs: 63_000, endMs: 65_000 });
		session.hear({ text: 'it works, kind of', startMs: 65_000, endMs: 67_000 });
		const report = session.report(67_000);
		expect(part(report.fillers).words).toEqual([{ word: 'kind of', count: 1 }]);
		expect(part(report.repeats).stumbles).toEqual([]);
	});

	it.each([
		['fr', 'très très bien'],
		['es', 'muy muy bien'],
		['de', 'ganz ganz gut'],
	])('hears emphasis in %s, not a slip', (language, text) => {
		const session = start({ language });
		talk(session, 120, 60);
		session.hear({ text, startMs: 60_000, endMs: 62_000 });
		expect(part(session.report(62_000).repeats).stumbles).toEqual([]);
	});

	it('leaves out what is not usable in the host settings', () => {
		const session = start({
			fillers: [1, null, 'right then'] as unknown as string[],
			wording: [{}, null, { phrase: 'synergy' }] as unknown as [],
		});
		talk(session, 120, 60);
		session.hear({ text: 'right then synergy', startMs: 60_000, endMs: 62_000 });
		const report = session.report(62_000);
		expect(part(report.fillers).words).toEqual([{ word: 'right then', count: 1 }]);
		expect(part(report.wording).phrases).toMatchObject([{ word: 'synergy', count: 1 }]);
		expect(() => start({ fillers: 'um' as unknown as string[] })).not.toThrow();
	});

	it('finds stumbles and words used often, but not the slides’ own', () => {
		const session = start({ slides: [{ index: 0, paragraphs: ['Revenue grew'] }] });
		talk(session, 120, 60);
		for (let round = 0; round < 6; round += 1) {
			const startMs = 60_000 + round * 5000;
			session.hear({
				text: 'the the amazing revenue there',
				startMs,
				endMs: startMs + 2000,
			});
		}
		session.hear({ text: 'he had had 5 5 people', startMs: 95_000, endMs: 97_000 });
		const repeats = part(session.report(97_000).repeats);
		expect(repeats.stumbles).toEqual([{ word: 'the', count: 6 }]);
		expect(repeats.overused).toEqual([{ word: 'amazing', count: 6 }]);
	});

	it('suggests other wording, the host’s own too', () => {
		const session = start({ wording: [{ phrase: 'Synergy', suggestion: 'teamwork' }] });
		talk(session, 120, 30);
		session.hear({ text: 'Hello you guys, synergy!', startMs: 30_000, endMs: 32_000 });
		expect(part(session.report(32_000).wording).phrases).toEqual([
			{ word: 'Synergy', count: 1, suggestion: 'teamwork' },
			{ word: 'you guys', count: 1, suggestion: 'everyone' },
		]);
	});

	it('says what is missing instead of guessing', () => {
		const none = start({ hasRecognition: false }).report(1000);
		const noRecognition = { isAvailable: false, reason: 'noRecognition' };
		const noSound = { isAvailable: false, reason: 'noSound' };
		expect(none).toEqual({
			durationMs: 1000,
			slideCount: 0,
			isPartlyRecognized: false,
			pace: noRecognition,
			fillers: noRecognition,
			repeats: noRecognition,
			wording: noRecognition,
			reading: noRecognition,
			pauses: noSound,
			pitch: noSound,
			loudness: noSound,
		});
		const foreign = start({ language: 'xx-YY' });
		talk(foreign, 120, 60);
		expect(foreign.report(60_000)).toMatchObject({
			pace: { reason: 'language' },
			fillers: { reason: 'language' },
			repeats: { reason: 'language' },
			reading: { reason: 'noSlideText' },
		});
		const brief = start();
		talk(brief, 120, 5);
		expect(brief.report(5000)).toMatchObject({
			pace: { reason: 'tooShort' },
			fillers: { reason: 'tooShort' },
		});
	});

	it('looks languages up by their base, and nothing else', () => {
		expect(coachLanguage('en-GB')).toBe(coachLanguage('EN'));
		expect(coachLanguage('constructor')).toBeUndefined();
		expect(coachLanguage('')).toBeUndefined();
	});

	it('splits words the same for speech and slides', () => {
		const split = wordSplitter('en');
		expect(split('Don\u2019t stop: \u201CNow!\u201D')).toEqual(["don't", 'stop', 'now']);
		expect(wordSplitter('not a language!')('one, two-three')).toEqual(['one', 'two-three']);
		expect(placesOf(['a', 'b', 'a', 'b'], ['a', 'b'])).toEqual([0, 2]);
		expect(placesOf(['a'], [])).toEqual([]);
	});
});

describe('reading from the slide', () => {
	const line = 'Our customers in the north bought twice as many bicycles this spring';
	const slides = [
		{ index: 0, paragraphs: [line, 'Three new shops'] },
		{ index: 1, paragraphs: [line] },
		{ index: 2, paragraphs: ['Thank you'] },
	];

	it('is seen when the text is said word for word, and only on that slide', () => {
		const session = start({ slides });
		session.showSlide(0);
		session.hear({ text: 'Our customers in the north', startMs: 0, endMs: 3000 });
		session.hear({
			text: 'bought twice as many bicycles this spring.',
			startMs: 3000,
			endMs: 8000,
		});
		session.showSlide(1);
		session.hear({
			text: 'People there cycle more since the winter',
			startMs: 8000,
			endMs: 12_000,
		});
		session.showSlide(2);
		talk(session, 120, 30, 12_000);
		const report = session.report(42_000);
		expect(report.slideCount).toBe(3);
		expect(part(report.reading).slides).toEqual([
			{ slideIndex: 0, share: 1, isRead: true },
			{ slideIndex: 1, share: 0, isRead: false },
		]);
	});
});

describe('tips', () => {
	it('come one at a time and do not repeat at once', () => {
		const session = start();
		talk(session, 204, 20);
		expect(session.tip(20_000)).toEqual({ kind: 'slowDown' });
		expect(session.tip(21_000)).toBeUndefined();
		talk(session, 204, 20, 20_000);
		expect(session.tip(40_000)).toBeUndefined();
		talk(session, 84, 25, 40_000);
		expect(session.tip(65_000)).toEqual({ kind: 'speedUp' });
	});

	it('name the filler and the wording', () => {
		const session = start();
		session.hear({ text: 'um you guys um so um', startMs: 0, endMs: 4000 });
		expect(session.tip(4000)).toEqual({
			kind: 'wording',
			word: 'you guys',
			suggestion: 'everyone',
		});
		expect(session.tip(13_000)).toEqual({ kind: 'filler', word: 'um' });
		expect(session.tip(60_000)).toBeUndefined();
	});

	it('mention reading once for a slide, and a flat voice from the sound alone', () => {
		const text = 'We will open seven new shops in the west';
		const session = start({ slides: [{ index: 0, paragraphs: [text] }] });
		session.showSlide(0);
		session.hear({ text, startMs: 0, endMs: 4000 });
		expect(session.tip(4000)).toEqual({ kind: 'reading' });
		expect(session.tip(90_000)).toBeUndefined();

		const rate = 16_000;
		const sound = createSoundAnalyzer(rate);
		sound.push(quiet(rate, 1));
		sound.push(speak(rate, { seconds: 45, pitch: () => 120 }));
		expect(start({ hasRecognition: false, sound }).tip(46_000)).toEqual({ kind: 'flat' });
	});

	it('praise a good pace', () => {
		const session = start();
		talk(session, 132, 20);
		expect(session.tip(20_000)).toEqual({ kind: 'goodPace' });
	});
});
