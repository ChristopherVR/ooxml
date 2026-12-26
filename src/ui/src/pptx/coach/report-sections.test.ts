/** What the report of a rehearsal says, and what a speaker could read out from a slide. */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import type { CoachGap, CoachReport } from 'ooxml-core/speech';
import { describe, expect, it } from 'vitest';

import { loadCoachText } from './coach-text';
import { clockTime, reportSections } from './report-sections';
import { slideParagraphs } from './slide-paragraphs';

const gap = (reason: CoachGap) => ({ isAvailable: false as const, reason });
const report = (more: Partial<CoachReport> = {}): CoachReport => ({
	durationMs: 65_400,
	slideCount: 3,
	isPartlyRecognized: false,
	pace: gap('tooShort'),
	fillers: gap('noRecognition'),
	repeats: gap('noRecognition'),
	wording: gap('language'),
	reading: gap('noSlideText'),
	pauses: gap('noSound'),
	pitch: gap('noSound'),
	loudness: gap('noSound'),
	...more,
});
const sections = async (more?: Partial<CoachReport>) => {
	const text = await loadCoachText('en');
	return { text, all: reportSections(report(more), text) };
};

describe('the report', () => {
	it('starts with the time and the slides', async () => {
		const { all } = await sections();
		expect(all[0]).toMatchObject({ id: 'summary', lines: ['Time: 1:05', 'Slides: 3'] });
		expect(clockTime(3_600_000)).toBe('60:00');
	});

	it('says that words were missed, and does not count what is not there', async () => {
		const pauses = { isAvailable: true as const, count: 0, averageMs: 0, longestMs: 0 };
		const { text, all } = await sections({
			isPartlyRecognized: true,
			pauses: { ...pauses, longCount: 0, speakingShare: 1 },
		});
		expect(all[0]?.lines).toContain(text.t('partlyRecognized'));
		expect(all.find(({ id }) => id === 'pauses')?.lines).toEqual([text.t('noPauses')]);
	});

	it('says why a part was not measured, after all that was', async () => {
		const { text, all } = await sections({
			pitch: { isAvailable: true, semitones: 1, flatShare: 0.9, isFlat: true },
		});
		expect(all.map(({ id }) => id).slice(0, 3)).toEqual(['summary', 'pitch', 'pace']);
		expect(all[1]?.lines).toEqual([text.t('pitchFlat')]);
		expect(all.find(({ id }) => id === 'fillers')).toMatchObject({
			isGap: true,
			lines: [text.t('noRecognition')],
		});
	});

	it('shows the pace through the rehearsal against its target', async () => {
		const { text, all } = await sections({
			pace: {
				isAvailable: true,
				wordsPerMinute: 150,
				target: { min: 100, max: 165 },
				verdict: 'good',
				timeline: [
					{ startMs: 0, wordsPerMinute: 100 },
					{ startMs: 60_000, wordsPerMinute: 200 },
				],
				isEstimated: true,
			},
		});
		const pace = all.find(({ id }) => id === 'pace');
		expect(pace?.lines).toEqual([
			text.t('good'),
			text.t('paceTarget', { min: '100', max: '165' }),
			text.t('estimated'),
		]);
		expect(pace?.bars?.values).toEqual([
			{ time: '0:00', value: '100', share: 0.5, isGood: true },
			{ time: '1:00', value: '200', share: 1, isGood: false },
		]);
	});

	it('names the words and the slides that were read out', async () => {
		const { text, all } = await sections({
			fillers: { isAvailable: true, total: 4, perMinute: 2, words: [{ word: 'um', count: 4 }] },
			reading: {
				isAvailable: true,
				slides: [
					{ slideIndex: 0, share: 1, isRead: true },
					{ slideIndex: 1, share: 0, isRead: false },
					{ slideIndex: 2, share: 0.9, isRead: true },
				],
			},
		});
		expect(all.find(({ id }) => id === 'fillers')).toMatchObject({ value: '4', items: ['um (4)'] });
		expect(all.find(({ id }) => id === 'reading')?.lines[0]).toBe(
			text.t('readSlides', { slides: '1 and 3' }),
		);
	});
});

it('takes the text below the titles, also from groups', () => {
	const text = (value: string, more: object = {}) =>
		({ id: value, type: 'text', text: value, ...more }) as unknown as PptxElement;
	const slide = {
		elements: [
			text('Title', { placeholderType: 'ctrTitle' }),
			text('First\nSecond\n '),
			text('Unseen', { hidden: true }),
			{ id: 'g', type: 'group', children: [text('Inside')] },
			text('7', { placeholderType: 'sldNum' }),
		],
	} as unknown as PptxSlide;
	expect(slideParagraphs([slide])).toEqual([
		{ index: 0, paragraphs: ['First', 'Second', 'Inside'] },
	]);
});
