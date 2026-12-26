/**
 * What the report of a rehearsal says: what a speaker can change most comes first, and what could
 * not be measured last.
 *
 * @module coach/report-sections
 */
import type { CoachGap, CoachPart, CoachReport, WordCount } from 'ooxml-core/speech';

import type { CoachStrings } from './strings/en';
import type { CoachText } from './coach-text';

export interface ReportBar {
	/** Minutes and seconds from the start. */
	time: string;
	value: string;
	/** Of the longest bar, 0 to 1. */
	share: number;
	isGood: boolean;
}

export interface ReportSection {
	id: string;
	heading: string;
	/** The figure, when there is one. */
	value?: string | undefined;
	lines: readonly string[];
	/** It could not be measured, and {@link lines} say why. */
	isGap?: boolean;
	items?: readonly string[] | undefined;
	bars?: { label: string; values: readonly ReportBar[] } | undefined;
}

const GAPS: Record<CoachGap, keyof CoachStrings> = {
	noRecognition: 'noRecognition',
	noSound: 'noSound',
	language: 'languageGap',
	tooShort: 'tooShort',
	noSlideText: 'noSlideText',
};

export function clockTime(ms: number): string {
	const seconds = Math.round(ms / 1000);
	return `${Math.floor(seconds / 60)}:${String(seconds % 60).padStart(2, '0')}`;
}

export function reportSections(report: CoachReport, text: CoachText): ReportSection[] {
	const { t, lang } = text;
	const number = new Intl.NumberFormat(lang, { maximumFractionDigits: 1 });
	const count = (value: number): string => number.format(value);
	const list = (values: readonly string[]): string =>
		new Intl.ListFormat(lang, { type: 'conjunction' }).format(values);
	const words = (values: readonly WordCount[]): string[] =>
		values.map(({ word, count: times }) => `${word} (${count(times)})`);
	const section = <T>(
		id: string,
		heading: keyof CoachStrings,
		part: CoachPart<T>,
		say: (part: T) => Omit<ReportSection, 'id' | 'heading'>,
	): ReportSection => ({
		id,
		heading: t(heading),
		...(part.isAvailable ? say(part) : { lines: [t(GAPS[part.reason])], isGap: true }),
	});

	const parts: ReportSection[] = [
		{
			id: 'summary',
			heading: t('summary'),
			lines: [
				`${t('time')}: ${clockTime(report.durationMs)}`,
				`${t('slides')}: ${count(report.slideCount)}`,
				...(report.isPartlyRecognized ? [t('partlyRecognized')] : []),
			],
		},
		section('pace', 'pace', report.pace, (pace) => {
			const { target, timeline } = pace;
			const most = Math.max(target.max, ...timeline.map((step) => step.wordsPerMinute));
			return {
				value: t('paceValue', { count: count(pace.wordsPerMinute) }),
				lines: [
					t(pace.verdict),
					t('paceTarget', { min: count(target.min), max: count(target.max) }),
					...(pace.isEstimated ? [t('estimated')] : []),
				],
				bars:
					timeline.length > 1
						? {
								label: t('paceTimeline'),
								values: timeline.map(({ startMs, wordsPerMinute }) => ({
									time: clockTime(startMs),
									value: count(wordsPerMinute),
									share: wordsPerMinute / most,
									isGood: wordsPerMinute >= target.min && wordsPerMinute <= target.max,
								})),
							}
						: undefined,
			};
		}),
		section('fillers', 'fillers', report.fillers, ({ total, words: said }) => ({
			value: total ? count(total) : undefined,
			lines: [...(total ? [] : [t('noFillers')]), t('fillersNote')],
			items: words(said),
		})),
		section('repeats', 'repeats', report.repeats, ({ stumbles, overused }) => {
			const lines = [
				...(stumbles.length ? [`${t('stumbles')}: ${list(words(stumbles))}`] : []),
				...(overused.length ? [`${t('overused')}: ${list(words(overused))}`] : []),
			];
			return { lines: lines.length ? lines : [t('noRepeats')] };
		}),
		section('wording', 'wordingReport', report.wording, ({ phrases }) => ({
			lines: phrases.length ? [] : [t('noWording')],
			items: phrases.map(({ word, suggestion }) =>
				suggestion ? t('wordingSuggestion', { word, suggestion }) : t('wording', { word }),
			),
		})),
		section('reading', 'readingReport', report.reading, ({ slides }) => {
			const read = slides.filter(({ isRead }) => isRead).map(({ slideIndex }) => slideIndex + 1);
			return {
				lines: read.length
					? [t('readSlides', { slides: list(read.map(count)) }), t('reading')]
					: [t('noReading')],
			};
		}),
		section('pauses', 'pauses', report.pauses, (pauses) => ({
			lines: [
				pauses.count
					? t('pausesValue', {
							count: count(pauses.count),
							average: count(pauses.averageMs / 1000),
							longest: count(pauses.longestMs / 1000),
						})
					: t('noPauses'),
			],
		})),
		section('pitch', 'pitch', report.pitch, ({ isFlat }) => ({
			lines: [t(isFlat ? 'pitchFlat' : 'pitchVaried')],
		})),
		section('loudness', 'loudness', report.loudness, ({ isQuiet }) => ({
			lines: [t(isQuiet ? 'quiet' : 'clear')],
		})),
	];
	return [...parts.filter((part) => !part.isGap), ...parts.filter((part) => part.isGap)];
}
