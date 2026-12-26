/**
 * Whether the speaker reads the slide out: how many of the slide's runs of five words were said
 * word for word while it was shown. Titles, short items and numbers do not count, because
 * everybody says those.
 *
 * @module speech/reading
 */
import type { ReadingReport } from './types';
import type { SplitWords } from './words';

const RUN = 5;
/** Items shorter than this are said anyway. */
const LEAST_WORDS = 6;
/** Above this share the slide counts as read out. */
export const READ_SHARE = 0.6;

export interface CoachSlide {
	index: number;
	/** The text below the title, a paragraph each. */
	paragraphs: readonly string[];
}

const withoutNumbers = (words: readonly string[]): string[] =>
	words.filter((word) => !/^\p{N}/u.test(word));

function* runsOf(words: readonly string[]): Generator<string> {
	for (let start = 0; start + RUN <= words.length; start += 1) {
		yield words.slice(start, start + RUN).join(' ');
	}
}

export interface ReadingTracker {
	hear(slideIndex: number, words: readonly string[]): void;
	share(slideIndex: number): number | undefined;
	/** The slides shown that have text to read. */
	report(): ReadingReport['slides'];
}

export function trackReading(slides: readonly CoachSlide[], split: SplitWords): ReadingTracker {
	/** The runs of each slide's text and whether each was said. */
	const texts = new Map<number, Map<string, boolean>>();
	for (const { index, paragraphs } of slides) {
		const runs = paragraphs
			.map((paragraph) => withoutNumbers(split(paragraph)))
			.filter((words) => words.length >= LEAST_WORDS)
			.flatMap((words) => [...runsOf(words)]);
		if (runs.length > 0) texts.set(index, new Map(runs.map((run) => [run, false])));
	}
	const shown = new Set<number>();
	/** The last words on the slide, for a run that goes on in the next phrase. */
	let tail: { slideIndex: number; words: string[] } = { slideIndex: -1, words: [] };

	function share(slideIndex: number): number | undefined {
		const runs = texts.get(slideIndex);
		if (!runs) return undefined;
		return [...runs.values()].filter(Boolean).length / runs.size;
	}

	return {
		share,
		hear(slideIndex, words) {
			const runs = texts.get(slideIndex);
			if (!runs) return;
			shown.add(slideIndex);
			const heard = [
				...(tail.slideIndex === slideIndex ? tail.words : []),
				...withoutNumbers(words),
			];
			for (const run of runsOf(heard)) if (runs.has(run)) runs.set(run, true);
			tail = { slideIndex, words: heard.slice(1 - RUN) };
		},
		report() {
			return [...shown]
				.sort((a, b) => a - b)
				.map((slideIndex) => {
					const value = share(slideIndex) ?? 0;
					return { slideIndex, share: value, isRead: value > READ_SHARE };
				});
		},
	};
}
