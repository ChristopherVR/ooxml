/** Random three-person sessions (see collaboration-fuzz.test-support.ts). */
import { describe, expect, it } from 'vitest';

import type { Mix } from './collaboration-fuzz.test-support';
import { runSession } from './collaboration-fuzz.test-support';

const SEEDS = Number(process.env.COLLAB_FUZZ_SEEDS ?? 25);

const failures = (mix: Mix, check: 'all' | 'bad'): string[] =>
	Array.from({ length: SEEDS }, (_, seed) => seed + 1).flatMap((seed) => {
		const { lost, bad } = runSession(seed, mix);
		return [...bad, ...(check === 'all' ? lost : [])].map((what) => `${seed}: ${what}`);
	});

describe('three people edit one deck', () => {
	it.each<[string, Mix]>([
		['edits', { serial: true }],
		['edits and moves', { serial: true, moves: true }],
		['edits, moves and grouping', { serial: true, moves: true, group: true }],
	])('nobody loses anything when the latest room state is known: %s', (_name, mix) => {
		expect(failures(mix, 'all')).toStrictEqual([]);
	});

	it.each<[string, Mix]>([
		['edits', {}],
		['edits with undo', { undo: true }],
		['edits and moves with undo', { moves: true, undo: true }],
	])('everyone ends up with one deck, with nothing twice: %s', (_name, mix) => {
		expect(failures(mix, 'bad')).toStrictEqual([]);
	});
});
