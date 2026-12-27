/** Paragraphs that were joined and broken again elsewhere: their words belong together. */
import { expect, it } from 'vitest';

import type { TextSegment } from '../../index';
import { matchParagraphs } from './collaboration-paragraphs';
import { rebaseTextSegments } from './collaboration-rebase-text';

const matched = (base: string, next: string): string =>
	matchParagraphs(base.split('\n'), next.split('\n'))
		.map(({ from, fromEnd, to, toEnd }) => `${from}-${fromEnd}>${to}-${toEnd}`)
		.join(' ');
const segments = (text: string): TextSegment[] =>
	text
		.split('\n')
		.flatMap((line, index) => [
			...(index > 0 ? [{ text: '', style: {}, isParagraphBreak: true }] : []),
			{ text: line, style: {} },
		]);
const rebased = (base: string, local: string, room: string): string =>
	rebaseTextSegments(segments(base), segments(local), segments(room))
		.map((run) => (run.isParagraphBreak ? '\n' : run.text))
		.join('');

it.each([
	// Joined, and broken again at another word.
	[
		'alpha beta 150 gamma\ndelta 2024 epsilon',
		'alpha beta 150 ay3q delta \n2024 epsilon',
		'0-2>0-2',
	],
	// Joined with both.
	['gamma\ndelta \n2024 epsilon', 'gamma delta  2024 epsilon', '0-3>0-1'],
	// Not one because of a word that many paragraphs have.
	['one two three four\nfive six', 'one two three four\nfive six\nfour', '0-1>0-1 1-2>1-2'],
])('matches %j with %j', (base, next, expected) => {
	expect(matched(base, next)).toBe(expected);
});

it.each([
	[
		'joined by one, changed by the other',
		'gamma delta  2024 epsilon',
		'gamma\ndelta \n9203 epsilon',
		'gamma delta  9203 epsilon',
	],
	[
		'partly joined',
		'gamma delta \n2024 epsilon',
		'gamma\ndelta \n9203 epsilon',
		'gamma delta \n9203 epsilon',
	],
])('has each word once: %s', (_name, room, local, expected) => {
	expect(rebased('gamma\ndelta \n2024 epsilon', local, room)).toBe(expected);
});

it('breaks in front of a word that the other one changed and joined', () => {
	const base = 'alpha beta 150 gamma\ndelta 2024 epsilon';
	const local = 'alpha beta 150 gamma\n\ndelta 2024 epsilon';
	const room = 'alpha beta 150 gamma Felta 2024 epsilon';
	expect(rebased(base, local, room)).toBe('alpha beta 150 gamma \n\nFelta 2024 epsilon');
});

it('leaves one separator when both took out the same word with another one of its spaces', () => {
	const base = 'alpha beta 150';
	expect(rebased(base, 'alpha 150', 'alpha 150')).toBe('alpha 150');
	expect(rebased('alpha beta gamma\ndelta', 'alpha beta delta', 'alpha beta\ndelta')).toMatch(
		/^alpha beta\s+delta$/u,
	);
});
