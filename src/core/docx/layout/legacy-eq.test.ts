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

	/** The texts drawn, with where each starts, and the whole drawing. */
	function drawn(code: string, ...more: string[]) {
		const svg = displayRuns(field('EQ ' + code, ...more).runs)[0]!.object!.chart!.svg!;
		const texts = new Map(
			[...svg.matchAll(/<text x="([^"]+)" y="([^"]+)"[^>]*>([^<]*)</gu)].map((match) => [
				match[3]!,
				{ x: Number(match[1]), y: Number(match[2]) },
			]),
		);
		return { svg, at: (text: string) => texts.get(text)! };
	}

	it('aligns array columns and spaces rows and columns by points', () => {
		// Between the two texts: the drawing keeps a margin of its own at its left edge.
		const slackOf = (code: string) => {
			const { at } = drawn(code);
			return at('i').x - at('WWWW').x;
		};
		for (const [option, x] of [
			['\\al', 0],
			['', 1],
			['\\ar', 2],
		] as const) {
			const slack = slackOf(`\\a${option}(WWWW,i)`);
			if (x === 0) expect(slack).toBe(0);
			else expect(slack).toBeGreaterThan(0);
			if (x === 2) expect(slack).toBeCloseTo(2 * slackOf('\\a(WWWW,i)'), 1);
		}
		const plain = drawn('\\a\\co2\\hs0(a,b,c,d)');
		const spaced = drawn('\\a \\co2 \\vs 6 \\hs12 (a,b,c,d)');
		const gap = (item: typeof plain, axis: 'x' | 'y', from: string, to: string) =>
			item.at(to)[axis] - item.at(from)[axis];
		expect(gap(spaced, 'x', 'a', 'b') - gap(plain, 'x', 'a', 'b')).toBeCloseTo(16, 1);
		expect(gap(spaced, 'y', 'a', 'c') - gap(plain, 'y', 'a', 'c')).toBeCloseTo(8, 1);
	});

	it('draws integrals, sums and products with limits over or beside them', () => {
		const tall = drawn('\\i(1,2,xdx)');
		expect(tall.at('2').y).toBeLessThan(tall.at('∫').y);
		expect(tall.at('1').y).toBeGreaterThan(tall.at('∫').y);
		const beside = drawn('\\i\\su\\in(1,2,x)');
		expect(beside.at('1').x).toBeGreaterThan(beside.at('∑').x);
		expect(beside.at('1').x).toBe(beside.at('2').x);
		expect(drawn('\\i\\pr(,,x)').svg).toContain('>∏<');
		expect(drawn('\\i\\fc\\U(a,b,x)').at('U')).toBeDefined();
	});

	it('draws brackets of one side or of a named character', () => {
		const braces = (code: string) =>
			[...drawn(code).svg.matchAll(/>([[\]{}()|])</gu)].map((match) => match[1]).join('');
		expect(braces('\\b(a)')).toBe('()');
		expect(braces('\\b\\bc\\{(a)')).toBe('{}');
		expect(braces('\\b\\bc\\|(a)')).toBe('||');
		expect(braces('\\b\\lc\\{(\\a\\al(a,b))')).toBe('{');
		expect(braces('\\b\\lc\\[\\rc\\)(a)')).toBe('[)');
	});

	it('draws the borders a box asks for', () => {
		expect(drawn('\\x(a)').svg).toContain('<rect ');
		const { svg } = drawn('\\x\\to \\bo(a)');
		expect(svg).not.toContain('<rect ');
		expect(svg.match(/<line /gu)).toHaveLength(2);
	});

	it('moves, underlines and lists operands inside other expressions', () => {
		const shifted = drawn('\\l(a\\s\\up6(b),c\\s\\do3(d))');
		expect(shifted.at('a').y - shifted.at('b').y).toBeCloseTo(8, 1);
		expect(shifted.at('d').y - shifted.at('c').y).toBeCloseTo(4, 1);
		const line = drawn('\\x(a\\d\\fo30\\li()b)');
		expect(line.svg.match(/<line /gu)).toHaveLength(1);
		expect(line.at('b').x - drawn('\\x(ab)').at('ab').x).toBeGreaterThan(40);
		// Moving back never leaves the drawing.
		expect(drawn('\\x(a\\d\\ba100()b)').at('b').x).toBeGreaterThanOrEqual(0);
	});

	it('draws an overstrike whose operands hold expressions, and one inside another', () => {
		const { svg, at } = drawn('\\o\\al(\\f(1,2),WWWWW)');
		expect(svg).toContain('<line ');
		// At the left edge, inside the pixel of margin that every equation drawing has.
		expect(at('WWWWW').x).toBe(1);
		expect(at('WWWWW').x).toBeLessThan(at('1').x);
		expect(drawn('\\f(\\o(a,b),c)').at('b')).toBeDefined();
		expect(drawn('\\o(x\\o(y,z),w)').at('w')).toBeDefined();
	});

	it('draws several switches of one field after each other, with the text beside them', () => {
		// The example of Microsoft's description of the field.
		const scripts = drawn('\\s\\up8(UB)\\s\\do8(2)');
		expect(scripts.at('2').x).toBeGreaterThan(scripts.at('UB').x);
		expect(scripts.at('2').y - scripts.at('UB').y).toBeCloseTo(16 * (96 / 72), 1);
		const { svg, at } = drawn('f(x) =\\b\\lc\\{(\\f(1,2))\\s\\up10(3) end ');
		expect([...svg.matchAll(/<text [^>]*>([^<]*)</gu)].map((match) => match[1]).join('')).toBe(
			'f(x) ={123 end',
		);
		expect(at('1').x).toBeGreaterThan(at('=').x);
		expect(at('3').x).toBeGreaterThan(at('1').x);
		expect(drawn('\\i\\in(0,1,f(t) dt)').at('f(t) dt')).toBeDefined();
		// A move back needs something before it, which another switch is.
		expect(drawn('\\r(x)\\d\\ba2()\\r(y)').at('y')).toBeDefined();
	});

	it('stacks the elements of one script switch at the left edge', () => {
		const { at } = drawn('\\s(WWW,i,jj)');
		expect(at('i').x).toBe(at('WWW').x);
		expect(at('jj').x).toBe(at('WWW').x);
		expect(at('i').y).toBeGreaterThan(at('WWW').y);
		expect(at('jj').y).toBeGreaterThan(at('i').y);
		const heightOf = (code: string) => Number(/height="([^"]+)"/u.exec(drawn(code).svg)![1]);
		expect(heightOf('\\s\\ai6\\di3(a,b)') - heightOf('\\s(a,b)')).toBeCloseTo(12, 1);
	});

	it('makes a variable-height operator as tall as its operand', () => {
		const sign = (code: string) =>
			/<text transform="[^"]*scale\(1 ([\d.]+)\)"/u.exec(drawn(code).svg);
		expect(sign('\\i\\fc\\U(a,b,\\f(1,2))')).toBeNull();
		expect(Number(sign('\\i\\vc\\U(a,b,\\f(1,2))')![1])).toBeGreaterThan(1.5);
	});

	it('keeps the bold and italic of each run of the instruction', () => {
		const { runs } = field('EQ \\f(ab', 'c', 'd,2)');
		runs[2]!.bold = true;
		runs[2]!.italic = true;
		const svg = displayRuns(runs)[0]!.object!.chart!.svg!;
		expect(svg).toMatch(/<text [^>]*font-style="italic" font-weight="bold"[^>]*>c</u);
		expect(svg).toMatch(/<text (?![^>]*font-style)[^>]*>ab</u);
		expect(svg.match(/font-weight/gu)).toHaveLength(1);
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
		'\\i(a,b)',
		'\\s(a)',
		'\\s\\up4(a,b)',
		'plain text',
		'a\\,b',
		'\\r(x),\\r(y)',
		'\\r(x))',
		'\\r(x) (y',
		'\\r(f(a,b))',
		'\\r(x) \\q(y)',
		'\\d\\fo10()',
		'\\d\\ba10()',
		'\\d\\li(a)',
		'\\b\\lc(a)',
		'\\x\\up(a)',
		'\\a\\vs200(1,2)',
		'\\a(,)',
		'\\r(\\f(a,b)',
		'\\a\\co0(1,2)',
		'\\r('.repeat(100) + 'a' + ')'.repeat(100),
	])(
		'declines unsupported or malformed expressions without drawing a partial result: %s',
		(expr) => {
			expect(legacyEqFields(field('EQ ' + expr).runs).size).toBe(0);
		},
	);
});
