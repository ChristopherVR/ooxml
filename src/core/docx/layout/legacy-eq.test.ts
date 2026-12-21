import { describe, expect, it } from 'vitest';
import { createDocument, type TextRun } from '../model';
import { adaptDocumentModel } from './adapter';
import { withFieldCodeRuns } from './field-code-runs';
import type { LayoutParagraph } from './input';
import { legacyEqFields } from './legacy-eq';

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
	const display = legacyEqFields(runs).get(begin);
	return display && 'operands' in display ? display : undefined;
}

const texts = (result: ReturnType<typeof parse>) =>
	result?.operands.map(({ offsetPt, runs }) => [offsetPt, runs.map((run) => run.text).join('')]);

describe('overstrike fields', () => {
	it('reads shifted and plain operands with escaped punctuation', () => {
		const result = parse(' EQ \\o\\ar(\\s\\up 12(Top\\,), \\s\\do4 (Bottom) ;plain )');
		expect(result?.align).toBe('r');
		expect(texts(result)).toEqual([
			[12, 'Top,'],
			[-4, 'Bottom'],
			[0, 'plain '],
		]);
	});

	it('reads an enclosed character as the symbol and the text over it', () => {
		const result = parse('eq \\o\\ac(○,1)');
		expect(result?.align).toBe('c');
		expect(texts(result)).toEqual([
			[0, '○'],
			[0, '1'],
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

function displayRuns(runs: TextRun[], showCode = false) {
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'p', runs }];
	const result = withFieldCodeRuns(adaptDocumentModel(model), model, { all: showCode });
	return (result.sections[0]!.blocks[0] as LayoutParagraph).runs;
}

describe('legacy EQ expressions in Print Layout', () => {
	it('draws a split fraction with an indexed radical and escaped text in the instruction style', () => {
		const { runs } = field(' EQ \\F (A\\', ',B+\\r(3,x)+C,2) ');
		runs[1]!.fontSize = 15;
		runs[1]!.color = 'AA0011';
		const drawn = displayRuns(runs);
		expect(drawn.filter((run) => run.object)).toHaveLength(1);
		const svg = drawn[0]!.object!.chart!.svg!;
		expect(svg).toContain('color="#AA0011"');
		expect(svg).toContain('font-size="20"');
		expect(svg).toContain('<line ');
		expect(svg).toContain('<path ');
		expect([...svg.matchAll(/>([^<>]+)<\/text>/gu)].map((match) => match[1]).join('')).toBe(
			'A,B+x3+C2',
		);
		expect(runs.some((run) => run.equation)).toBe(false);
	});

	it('accepts a resultless separator, decimal commas, and a square root without a degree', () => {
		const { runs } = field(' EQ \\f(1,5;\\r(4)) ');
		runs.splice(-1, 0, { text: '', fieldChar: 'separate' });
		const svg = displayRuns(runs)[0]!.object!.chart!.svg!;
		expect(svg).toContain('>1,5<');
		expect(svg).toContain('>4<');
		expect(svg.match(/<text /gu)).toHaveLength(2);
		const shown = displayRuns(runs, true);
		expect(shown.map((run) => run.text).join('')).toBe('{ EQ \\f(1,5;\\r(4)) }');
		expect(shown.some((run) => run.object)).toBe(false);
	});

	it('lays out centered arrays by row and keeps escaped parentheses and XML characters as text', () => {
		const { runs } = field('EQ \\b(\\a \\ac \\co2(\\x(1),2,\\(3\\),<4&))');
		const svg = displayRuns(runs)[0]!.object!.chart!.svg!;
		expect(svg).toContain('<rect ');
		expect(svg).toContain('>(3)<');
		expect(svg).toContain('&lt;');
		expect(svg).toContain('&amp;');
		const y = [...svg.matchAll(/<text x="[^"]+" y="([^"]+)"/gu)].map((match) => Number(match[1]));
		expect(y[0]).toBe(y[1]);
		expect(y[2]).toBeGreaterThan(y[0]!);
	});

	it('leaves a saved field result alone', () => {
		const { runs } = field('EQ \\f(1,2)');
		runs.splice(-1, 0, { text: '', fieldChar: 'separate' }, { text: 'saved' });
		const drawn = displayRuns(runs);
		expect(drawn.some((run) => run.object)).toBe(false);
		expect(drawn.map((run) => run.text).join('')).toBe('saved');
	});

	it('does not include deleted instruction text in the final result', () => {
		const { begin, runs } = field('EQ \\f(', 'old', 'new', ',2)');
		runs[2]!.revision = { kind: 'delete', author: 'Ada', id: '1' };
		runs[3]!.revision = { kind: 'insert', author: 'Ada', id: '2' };
		const result = legacyEqFields(runs, 'final').get(begin);
		const omml = result && 'math' in result && result.math.equation?.omml;
		expect(omml).toContain('>new<');
		expect(omml).not.toContain('old');
	});

	it.each([
		'\\f(a)',
		'\\f(a,)',
		'\\f(a,b,c)',
		'\\r()',
		'\\r(1,2,3)',
		'\\f(\\i(a,b,c),d)',
		'\\r(x) extra',
		'\\r(\\f(a,b)',
		'\\a\\co0(1,2)',
		'\\a\\al(1,2)',
		'\\r('.repeat(100) + 'a' + ')'.repeat(100),
	])(
		'declines unsupported or malformed expressions without drawing a partial result: %s',
		(expr) => {
			expect(legacyEqFields(field('EQ ' + expr).runs).size).toBe(0);
		},
	);
});
