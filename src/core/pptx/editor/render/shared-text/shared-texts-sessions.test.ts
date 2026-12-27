/** Random sessions: everybody ends with the same text, and no word is torn, doubled or missing. */
import { describe, expect, it } from 'vitest';

import { runSession, type SessionOptions } from './test-support/random-sessions';

const SEEDS = Array.from({ length: 60 }, (_, index) => index + 1);
const problems = (seed: number, options: SessionOptions): unknown[] => {
	const { texts, torn, doubled, missing } = runSession(seed, options);
	const isSame = texts.every((text) => text === texts[0]);
	return isSame && torn.length + doubled.length + missing.length === 0
		? []
		: [{ seed, texts: isSame ? texts.slice(1) : texts, torn, doubled, missing }];
};

describe('people who write in one text at the same time', () => {
	it.each<[string, SessionOptions]>([
		['two who publish it', { typing: 0 }],
		['two who type', { typing: 1 }],
		['three', { people: 3 }],
	])('keep all their words whole: %s', { timeout: 60_000 }, (_name, options) => {
		expect(SEEDS.flatMap((seed) => problems(seed, options))).toStrictEqual([]);
	});

	it('keep them with undo, too', { timeout: 60_000 }, () => {
		expect(SEEDS.flatMap((seed) => problems(seed, { undo: true }))).toStrictEqual([]);
	});

	it.each([
		// Joined where the other typed at the end of the line.
		[13, { typing: 0 }],
		[16, { typing: 0 }],
		[48, { typing: 0 }],
		// Deleted while its author changed it.
		[75, { typing: 0 }],
		[280, { typing: 1 }],
	])('keep them in session %i, which once went wrong', (seed, options) => {
		expect(problems(seed, options)).toStrictEqual([]);
	});
});

it('is not worse for them when somebody has a released version', { timeout: 60_000 }, () => {
	const count = (released: readonly number[]): number =>
		SEEDS.filter((seed) => problems(seed, { released }).length > 0).length;
	const [mixed, released] = [count([1]), count([0, 1])];
	expect(mixed).toBeLessThanOrEqual(released);
});
