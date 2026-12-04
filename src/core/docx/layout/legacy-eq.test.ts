import { describe, expect, it } from 'vitest';
import type { TextRun } from '../model';
import { overstrikeFields } from './legacy-eq';

function field(...codes: string[]): { begin: TextRun; runs: TextRun[] } {
	const begin: TextRun = { text: '', fieldChar: 'begin' };
	const runs = [
		begin,
		...codes.map((fieldCode): TextRun => ({ text: '', fieldCode })),
		{ text: '', fieldChar: 'end' } as TextRun,
	];
	return { begin, runs };
}

function parse(...codes: string[]) {
	const { begin, runs } = field(...codes);
	return overstrikeFields(runs).get(begin);
}

const texts = (result: ReturnType<typeof parse>) =>
	result?.operands.map(({ offsetPt, runs }) => [offsetPt, runs.map((run) => run.text).join('')]);

describe('overstrikeFields', () => {
	it('reads shifted and plain operands with escaped punctuation', () => {
		const result = parse(' EQ \\o\\ar(\\s\\up 12(Top\\,), \\s\\do4 (Bottom) ;plain )');
		expect(result?.align).toBe('r');
		expect(texts(result)).toEqual([
			[12, 'Top,'],
			[-4, 'Bottom'],
			[0, 'plain '],
		]);
	});

	it('defaults the shift to 2 pt and accepts blanks before the parenthesis', () => {
		expect(texts(parse('EQ \\o(\t\\s\\up \t(A),\\s\\do\n(B))'))).toEqual([
			[2, 'A'],
			[-2, 'B'],
		]);
	});

	it('rejects malformed instructions', () => {
		expect(parse('EQ \\o(A,B')).toBeUndefined();
		expect(parse('EQ \\o(\\s\\up 200(A))')).toBeUndefined();
		expect(parse('EQ \\o(A) trailing')).toBeUndefined();
	});

	it('stays linear on long blank runs that never close', () => {
		const blanks = '\t'.repeat(200_000);
		const started = performance.now();
		expect(parse('EQ \\o(\\s\\up' + blanks + 'x')).toBeUndefined();
		expect(parse('EQ \\o(' + blanks + '\\s\\up 3' + blanks)).toBeUndefined();
		expect(parse('EQ \\o(A' + blanks)).toBeUndefined();
		expect(performance.now() - started).toBeLessThan(1000);
	});
});
