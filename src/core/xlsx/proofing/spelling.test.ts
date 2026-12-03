import { expect, it } from 'vitest';
import { createWorkbook } from '../workbook';
import { createEditSession } from '../edit/session';
import { replaceWordAt, spellingTargets, spellingTokens } from './spelling';

it('tokenises words and skips links, acronyms and one-letter words', () => {
	expect(spellingTokens("It's a tset of NASA café")).toEqual([
		{ word: "It's", start: 0 },
		{ word: 'tset', start: 7 },
		{ word: 'of', start: 12 },
		{ word: 'café', start: 20 },
	]);
	expect(spellingTokens('https://example.com/abc')).toEqual([]);
	expect(spellingTokens('a@b.com')).toEqual([]);
});

it('walks text constants in row-major order from a cell, skipping formulas', () => {
	const wb = createWorkbook({ sheets: ['S'] });
	const s = createEditSession(wb);
	s.setCellInput(0, 0, 1, 'second');
	s.setCellInput(0, 0, 0, 'first');
	s.setCellInput(0, 1, 0, '="formula"');
	s.setCellInput(0, 2, 0, 'third');
	s.setCellInput(0, 3, 0, '42');
	const all = spellingTargets(wb.sheets[0]!).targets.map((t) => t.text);
	expect(all).toEqual(['first', 'second', 'third']);
	expect(
		spellingTargets(wb.sheets[0]!, { from: { row: 0, col: 1 } }).targets.map((t) => t.text),
	).toEqual(['second', 'third']);
	expect(spellingTargets(wb.sheets[0]!, { maxCells: 1 }).targets).toHaveLength(1);
	expect(replaceWordAt('a tset b', 2, 'tset', 'test')).toBe('a test b');
});
