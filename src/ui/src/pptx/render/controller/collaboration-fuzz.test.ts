/** Random three-person sessions (see collaboration-fuzz.test-support.ts). */
import { describe, expect, it } from 'vitest';

import type { Mix } from './collaboration-fuzz.test-support';
import { runSession } from './collaboration-fuzz.test-support';

const SEEDS = Number(process.env.COLLAB_FUZZ_SEEDS ?? 25);
/** The first of them, to run a long check in parts. */
const FIRST = Number(process.env.COLLAB_FUZZ_FIRST ?? 1);

const failures = (mix: Mix, check: 'all' | 'bad'): string[] =>
	Array.from({ length: SEEDS }, (_, index) => FIRST + index).flatMap((seed) => {
		const { lost, bad } = runSession(seed, mix);
		return [...bad, ...(check === 'all' ? lost : [])].map((what) => `${seed}: ${what}`);
	});

describe('three people edit one deck', () => {
	it.each<[string, Mix]>([
		['edits', { serial: true }],
		['edits and moves', { serial: true, moves: true }],
		['edits, moves and grouping', { serial: true, moves: true, group: true }],
		['edits, columns and categories', { serial: true, columns: true }],
	])('nobody loses anything when the latest room state is known: %s', (_name, mix) => {
		expect(failures(mix, 'all')).toStrictEqual([]);
	});

	it.each<[string, Mix]>([
		['edits', {}],
		['edits with undo', { undo: true }],
		['edits, columns and categories with undo', { columns: true, undo: true }],
		['edits and moves with undo', { moves: true, undo: true }],
	])('everyone ends up with one deck, with nothing twice: %s', (_name, mix) => {
		expect(failures(mix, 'bad')).toStrictEqual([]);
	});

	// In these somebody is told, on their page only, that a change was not kept.
	it.each<[number, string, Mix]>([
		[39, 'moves with undo', { moves: true, undo: true }],
		[39, 'columns with undo', { columns: true, undo: true }],
		[39, 'edits with undo', { undo: true }],
		[126, 'columns with undo', { columns: true, undo: true }],
		[275, 'edits', {}],
	])('a notice is no difference between the decks: seed %i, %s', (seed, _name, mix) => {
		expect(runSession(seed, mix).bad).toStrictEqual([]);
	});

	it.each<[number, string, Mix]>([
		[74, 'a slide copied before a table arrived whole', {}],
		[198, 'the same, later', {}],
		[20348, 'a slide copied, with a table that this page never had', {}],
		[362, 'a paragraph broken where another types', {}],
		[395, 'the same', { undo: true }],
		[70, 'a table deleted before it arrived whole', { undo: true }],
		[350, 'a slide deleted with a chart', { undo: true }],
		[812, 'a table deleted while a row is added', { undo: true }],
		[838, 'a table deleted, and copies of it', { moves: true, undo: true }],
	])('keeps every table and chart, and each text once: seed %i, %s', (seed, _name, mix) => {
		expect(runSession(seed, mix).bad).toStrictEqual([]);
	});

	// Grouping what someone else just moved can still leave a shape twice or bring one back
	// (docs/shared/collab.md), but everyone must see the same.
	it('everyone sees the deck the room holds when changes arrive late', () => {
		const mix = { ordered: true, moves: true, group: true };
		expect(
			failures(mix, 'bad').filter((what) => /screen|diverged|endless|doubled/u.test(what)),
		).toStrictEqual([]);
	});
});
