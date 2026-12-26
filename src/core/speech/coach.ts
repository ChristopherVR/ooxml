/**
 * A rehearsal: takes the recognised phrases as they are spoken and the measured sound, gives short
 * tips on the way and a report at the end. Either source may be missing; the parts that need it
 * then say so. Phrases are counted and dropped, so no transcript is kept.
 *
 * @module speech/coach
 */
import { usableList, usablePace } from './host';
import { coachLanguage, type CoachWording } from './languages';
import { READ_SHARE, trackReading, type CoachSlide } from './reading';
import { LONG_PAUSE_MS, type SoundAnalyzer } from './sound';
import type { CoachGap, CoachPart, CoachReport, PaceReport, PaceTarget, WordCount } from './types';
import { createTips, LEAST_STEP_MS, MINUTE, verdictOf, type CoachTip } from './tips';
import { placesOf, wordSplitter } from './words';

/** Fewest words for a judgement. */
const LEAST_WORDS = 50;
const LEAST_SPEECH_MS = 20_000;
/**
 * Nobody presents faster or slower than this, in words per minute: such an estimate comes from
 * music, noise or a room full of people.
 */
const LIKELY_PACE = { min: 40, max: 300 };
/**
 * A phrase said faster than the first came without a start, because the browser gives finished
 * phrases only. It then took the second, unless the phrase before it ended later.
 */
const FASTEST_WORD_MS = 170;
const USUAL_WORD_MS = 450;
/** Less recognised speech than this share of the speech heard: part of it was missed. */
const RECOGNIZED_SHARE = 0.6;
/** An often used word: this many times, and this share of all words. */
const OVERUSED_COUNT = 5;
const OVERUSED_SHARE = 0.012;
const MOST_WORDS = 5;
/** Different words that are counted; nobody says more in a talk, a broken provider might. */
const MOST_DIFFERENT_WORDS = 50_000;
/** Words that are rightly said twice in a row. */
const RIGHTLY_TWICE = new Set(
	[
		'had that very really bye no yes many much more so too is there now hello okay blah',
		// A German relative clause: "die, die das sagen".
		'sehr ganz viel nein ja der die das sie',
		'très non oui nous vous',
		'muy no sí',
	].flatMap((list) => list.split(' ')),
);

export interface SpokenPhrase {
	text: string;
	/** From the start of the rehearsal. */
	startMs: number;
	endMs: number;
}

export interface CoachOptions {
	/** The language spoken, a BCP 47 tag. */
	language: string;
	slides?: readonly CoachSlide[] | undefined;
	/** Measured beside it when the microphone's sound may be analysed. */
	sound?: SoundAnalyzer | undefined;
	/** Whether phrases will come from speech recognition. */
	hasRecognition: boolean;
	/** The host's own choices; the built-in lists stay. */
	pace?: PaceTarget | undefined;
	fillers?: readonly string[] | undefined;
	wording?: readonly CoachWording[] | undefined;
}

export interface CoachSession {
	showSlide(index: number): void;
	/** A finished phrase, not a guess that recognition may still change. */
	hear(phrase: SpokenPhrase): void;
	/** What to show the speaker now, if anything. */
	tip(nowMs: number): CoachTip | undefined;
	report(durationMs: number): CoachReport;
}

const gap = (reason: CoachGap): { isAvailable: false; reason: CoachGap } => ({
	isAvailable: false,
	reason,
});

function add(counts: Map<string, number>, word: string, count = 1): void {
	if (counts.has(word) || counts.size < MOST_DIFFERENT_WORDS) {
		counts.set(word, (counts.get(word) ?? 0) + count);
	}
}

const mostUsed = (counts: ReadonlyMap<string, number>): WordCount[] =>
	[...counts]
		.map(([word, count]) => ({ word, count }))
		.sort((a, b) => b.count - a.count || (a.word < b.word ? -1 : 1));

export function createCoachSession(options: CoachOptions): CoachSession {
	const { sound, hasRecognition } = options;
	const split = wordSplitter(options.language);
	const language = coachLanguage(options.language);
	const target = usablePace(options.pace) ?? language?.pace;
	/** The built-in entries, then the host's own; one that is there already is not counted twice. */
	const patternsOf = <T extends string | CoachWording>(entries: readonly T[]) => {
		const known = new Set<string>();
		return entries.flatMap((entry) => {
			const phrase: unknown = typeof entry === 'string' ? entry : entry?.phrase;
			if (typeof phrase !== 'string') return [];
			const words = split(phrase);
			const key = words.join(' ');
			if (key === '' || known.has(key)) return [];
			known.add(key);
			return [{ entry, phrase, words }];
		});
	};
	const fillers = patternsOf([...(language?.fillers ?? []), ...usableList(options.fillers)]);
	const wording = patternsOf([...(language?.wording ?? []), ...usableList(options.wording)]);
	const longest = Math.max(1, ...[...fillers, ...wording].map(({ words }) => words.length));
	const reading = trackReading(options.slides ?? [], split);
	const topic = new Set(
		(options.slides ?? []).flatMap(({ paragraphs }) => paragraphs.flatMap(split)),
	);
	const ordinary = new Set([...(language?.common ?? []), ...fillers.flatMap(({ words }) => words)]);

	const shown = new Set<number>();
	let slideIndex = -1;
	let wordCount = 0;
	let speechMs = 0;
	let lastEnd = 0;
	let tail: string[] = [];
	const said = { fillers: new Map<string, number>(), wording: new Map<string, number>() };
	const used = new Map<string, number>();
	const stumbles = new Map<string, number>();
	/** By minute, from the start. */
	const course = new Map<number, { words: number; speechMs: number }>();
	const tips = createTips({ target, isFlat: () => sound?.isFlat === true });

	/** New places of `phrase` in the words just said, counting one that began in the last phrase. */
	const newCount = (
		phrase: readonly string[],
		words: readonly string[],
		notAfter: readonly string[] = [],
	): number => {
		// One word more than can belong to the phrase: the one before it.
		const before = tail.slice(-phrase.length);
		const all = [...before, ...words];
		return placesOf(all, phrase).filter(
			(place) => place > before.length - phrase.length && !notAfter.includes(all[place - 1] ?? ''),
		).length;
	};

	/** The sound has clearly more speech in it than recognition gave words for. */
	const isPartlyRecognized = (): boolean => {
		const speakingMs = sound?.report().speakingMs ?? 0;
		return speakingMs >= LEAST_SPEECH_MS && speechMs < speakingMs * RECOGNIZED_SHARE;
	};
	/** Recognition that failed, or that caught a few words of a long talk, says nothing about it. */
	const hasWords = (): boolean =>
		hasRecognition && (wordCount >= LEAST_WORDS || !isPartlyRecognized());

	function paceReport(): CoachPart<PaceReport> {
		if (!target) return gap('language');
		if (hasWords()) {
			if (wordCount < LEAST_WORDS || speechMs < LEAST_SPEECH_MS) return gap('tooShort');
			const wordsPerMinute = Math.round((wordCount / speechMs) * MINUTE);
			return {
				isAvailable: true,
				wordsPerMinute,
				target,
				verdict: verdictOf(wordsPerMinute, target),
				timeline: [...course]
					.filter(([, step]) => step.speechMs >= LEAST_STEP_MS)
					.map(([minute, step]) => ({
						startMs: minute * MINUTE,
						wordsPerMinute: Math.round((step.words / step.speechMs) * MINUTE),
					})),
				isEstimated: false,
			};
		}
		if (!sound) return gap('noRecognition');
		if (!language?.syllablesPerWord) return gap(language ? 'noRecognition' : 'language');
		const { syllables, speakingMs } = sound.report();
		if (speakingMs === 0) return gap('noSound');
		if (speakingMs < LEAST_SPEECH_MS) return gap('tooShort');
		const wordsPerMinute = Math.round(
			(syllables / language.syllablesPerWord / speakingMs) * MINUTE,
		);
		if (wordsPerMinute < LIKELY_PACE.min || wordsPerMinute > LIKELY_PACE.max) {
			return gap('noRecognition');
		}
		return {
			isAvailable: true,
			wordsPerMinute,
			target,
			verdict: verdictOf(wordsPerMinute, target),
			timeline: [],
			isEstimated: true,
		};
	}

	/** The parts that need words: the reason when they have none. */
	function wordGap(needsList: boolean): ReturnType<typeof gap> | undefined {
		if (!hasWords()) return gap('noRecognition');
		if (needsList) return gap('language');
		if (wordCount === 0 && sound?.report().speakingMs === 0) return gap('noSound');
		return wordCount < LEAST_WORDS ? gap('tooShort') : undefined;
	}

	return {
		showSlide(index) {
			slideIndex = index;
			shown.add(index);
		},
		hear({ text, startMs, endMs }) {
			const words = split(text);
			if (words.length === 0 || !Number.isFinite(startMs) || !Number.isFinite(endMs)) return;
			// Recognition may give rough or overlapping times: time never runs backwards here.
			const end = Math.max(endMs, startMs, lastEnd);
			const hasStart = end - startMs >= words.length * FASTEST_WORD_MS;
			const start = Math.max(hasStart ? startMs : end - words.length * USUAL_WORD_MS, lastEnd);
			const wait = start - lastEnd;
			const spoken = end - start + (wordCount > 0 && wait < LONG_PAUSE_MS ? wait : 0);
			lastEnd = end;
			wordCount += words.length;
			speechMs += spoken;
			const minute = Math.floor(start / MINUTE);
			const step = course.get(minute) ?? { words: 0, speechMs: 0 };
			course.set(minute, {
				words: step.words + words.length,
				speechMs: step.speechMs + spoken,
			});
			tips.hearPace(end, words.length, spoken);

			for (const { phrase, words: pattern } of fillers) {
				const count = newCount(pattern, words, language?.fillersNotAfter?.[pattern.join(' ')]);
				if (count === 0) continue;
				add(said.fillers, phrase, count);
				tips.hearFiller(phrase, count);
			}
			for (const { entry, phrase, words: pattern } of wording) {
				const count = newCount(pattern, words);
				if (count === 0) continue;
				add(said.wording, phrase, count);
				tips.hearWording(entry);
			}
			// Not across phrases: "this is it. It works" is no slip.
			let previous: string | undefined;
			for (const word of words) {
				if (word === previous && !/^\p{N}/u.test(word) && !RIGHTLY_TWICE.has(word)) {
					add(stumbles, word);
				}
				previous = word;
				if (word.length > 3 && !ordinary.has(word) && !topic.has(word)) add(used, word);
			}
			reading.hear(slideIndex, words);
			tail = [...tail, ...words].slice(-longest);
		},
		tip: (nowMs) =>
			tips.next(nowMs, {
				index: slideIndex,
				isRead: (reading.share(slideIndex) ?? 0) > READ_SHARE,
			}),
		report(durationMs) {
			const measured = sound?.report();
			const fillerCount = [...said.fillers.values()].reduce((sum, count) => sum + count, 0);
			const slides = reading.report();
			return {
				durationMs,
				slideCount: shown.size,
				isPartlyRecognized: hasRecognition && wordCount >= LEAST_WORDS && isPartlyRecognized(),
				pace: paceReport(),
				fillers: wordGap(fillers.length === 0) ?? {
					isAvailable: true,
					total: fillerCount,
					perMinute: speechMs > 0 ? (fillerCount / speechMs) * MINUTE : 0,
					words: mostUsed(said.fillers),
				},
				repeats: wordGap(!language) ?? {
					isAvailable: true,
					stumbles: mostUsed(stumbles),
					overused: mostUsed(used)
						.filter(({ count }) => count >= OVERUSED_COUNT && count / wordCount >= OVERUSED_SHARE)
						.slice(0, MOST_WORDS),
				},
				wording: wordGap(wording.length === 0) ?? {
					isAvailable: true,
					phrases: mostUsed(said.wording).map(({ word, count }) => ({
						word,
						count,
						suggestion: wording.find(({ phrase }) => phrase === word)?.entry.suggestion,
					})),
				},
				reading:
					wordGap(false) ??
					(slides.length === 0 ? gap('noSlideText') : { isAvailable: true, slides }),
				pauses: measured?.pauses ?? gap('noSound'),
				pitch: measured?.pitch ?? gap('noSound'),
				loudness: measured?.loudness ?? gap('noSound'),
			};
		},
	};
}
