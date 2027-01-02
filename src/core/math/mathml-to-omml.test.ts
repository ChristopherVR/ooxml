import { describe, expect, it } from 'vitest';

import { convertOmmlToLatex, convertOmmlToMathMl, ommlToXml } from './index';
import { convertMathmlToOmml, mathmlText } from './mathml-to-omml';

const math = (content: string) =>
	`<math xmlns="http://www.w3.org/1998/Math/MathML">${content}</math>`;
const latex = (content: string): string | undefined => {
	const omml = convertMathmlToOmml(math(content));
	return omml && convertOmmlToLatex(omml);
};
const xml = (content: string): string => ommlToXml(convertMathmlToOmml(math(content))!);

describe('convertMathmlToOmml', () => {
	it.each([
		['a superscript', '<msup><mi>x</mi><mn>2</mn></msup>', 'x^{2}'],
		['roots', '<msqrt><mi>a</mi><mo>+</mo><mi>b</mi></msqrt>', '\\sqrt{a+b}'],
		['a root of a degree', '<mroot><mi>x</mi><mn>3</mn></mroot>', '\\sqrt[3]{x}'],
		[
			'a stack without a bar',
			'<mfrac linethickness="0"><mi>n</mi><mi>k</mi></mfrac>',
			'{n \\atop k}',
		],
		[
			'a sum, and what it sums up to the next operator',
			'<munderover><mo>∑</mo><mrow><mi>i</mi><mo>=</mo><mn>1</mn></mrow><mi>n</mi></munderover><mi>i</mi><mo>=</mo><mi>s</mi>',
			'\\sum\\limits_{i=1}^{n}{i}=s',
		],
		[
			'a limit',
			'<munder><mi>lim</mi><mrow><mi>x</mi><mo>→</mo><mn>0</mn></mrow></munder><mo>&#x2061;</mo><mi>x</mi>',
			'\\lim_{x\\to 0}{x}',
		],
		[
			'functions, by their sign of application',
			'<msup><mi>sin</mi><mn>2</mn></msup><mo>&ApplyFunction;</mo><mi>&theta;</mi><mo>+</mo><mi>cos</mi><mo>&#x2061;</mo><mi>x</mi>',
			'\\sin^{2}{\\theta }+\\cos{x}',
		],
		[
			'brackets that match, and bars',
			'<mrow><mo>|</mo><mi>x</mi><mo>|</mo></mrow><mo>&le;</mo><mrow><mo fence="true">[</mo><mn>0</mn><mo>,</mo><mn>1</mn><mo fence="true">)</mo></mrow>',
			'\\left|x\\right|\\leq \\left[0,1\\right)',
		],
		[
			'a bracket on one side',
			'<mrow><mo fence="true"></mo><mfrac><mi>a</mi><mi>b</mi></mfrac><mo fence="true">|</mo></mrow>',
			'\\left.\\frac{a}{b}\\right|',
		],
		[
			'a matrix',
			'<mo>[</mo><mtable><mtr><mtd><mi>a</mi></mtd><mtd><mi>b</mi></mtd></mtr></mtable><mo>]</mo>',
			'\\begin{bmatrix}a & b\\end{bmatrix}',
		],
		[
			'accents and braces',
			'<mover accent="true"><mi>x</mi><mo>^</mo></mover><mover><mi>v</mi><mo>⃗</mo></mover><munder><munder><mi>a</mi><mo>⏟</mo></munder><mi>n</mi></munder>',
			'\\hat{x}\\vec{v}\\underbrace{a}_{n}',
		],
		[
			'scripts before the base',
			'<mmultiscripts><mi>C</mi><none/><mn>2</mn><mprescripts/><mn>6</mn><mn>14</mn></mmultiscripts>',
			'{}_{6}^{14}{C^{2}}',
		],
		[
			'mfenced with its separators',
			'<mfenced open="[" close=")" separators=";"><mi>a</mi><mi>b</mi></mfenced>',
			'\\left[a;b\\right)',
		],
		['letters of another alphabet', '<mi mathvariant="double-struck">R</mi>', 'ℝ'],
		['the variant of a style', '<mstyle mathvariant="bold"><mi>x</mi></mstyle>', '𝐱'],
		['what is there without showing', '<mphantom><mi>z</mi></mphantom>', '\\phantom{z}'],
		['a box', '<menclose notation="box"><mi>a</mi></menclose>', '\\boxed{a}'],
		['the children of an unknown element', '<foo><mi>a</mi></foo>', 'a'],
		[
			'a sign of two bars as one, which a bracket has room for',
			'<mfenced open="||" close="||"><mi>x</mi></mfenced>',
			'\\left\\|x\\right\\|',
		],
		[
			'brackets of more characters as what they are',
			'<mfenced open="&lt;&lt;" close="&gt;&gt;"><mi>x</mi><mi>y</mi></mfenced>',
			'<<x,y>>',
		],
		['a space by its name', '<mi>a</mi><mspace width="thickmathspace"/><mi>b</mi>', 'a\u2005b'],
		[
			'cells over columns and rows',
			'<mtable><mtr><mtd rowspan="2"><mi>a</mi></mtd><mtd><mi>x</mi></mtd></mtr><mtr><mtd><mi>b</mi></mtd></mtr><mtr><mtd columnspan="2"><mi>c</mi></mtd></mtr></mtable>',
			'\\begin{matrix}a & x \\\\  & b \\\\ c & \\end{matrix}',
		],
		['marked text', '<mtext><![CDATA[a<b & c]]></mtext>', '\\text{a<b & c}'],
		[
			'the source of a formula that has nothing else',
			'<semantics><annotation encoding="application/x-tex">x^2</annotation></semantics>',
			'x^{2}',
		],
		['words', '<mi>x</mi><mtext>&nbsp;if&nbsp;</mtext>', 'x\\text{ if }'],
	])('reads %s', (_name, content, expected) => {
		expect(latex(content)?.replaceAll('\u00a0', ' ')).toBe(expected);
	});

	it('leaves out what an annotation says again', () => {
		expect(
			latex(
				'<semantics><mi>x</mi><annotation encoding="application/x-tex">\\alpha</annotation><annotation-xml><mi>y</mi></annotation-xml></semantics>',
			),
		).toBe('x');
	});

	it('reads a prefixed namespace, and nothing from an empty formula', () => {
		const prefixed = convertMathmlToOmml(
			'<mml:math xmlns:mml="m"><mml:msup><mml:mi>x</mml:mi><mml:mn>2</mml:mn></mml:msup></mml:math>',
		);
		expect(convertOmmlToLatex(prefixed!)).toBe('x^{2}');
		expect(convertMathmlToOmml(math(''))).toBeUndefined();
		expect(convertMathmlToOmml('<p>x</p>')).toBeUndefined();
	});

	it('makes the structures a file has: a strike, and a row with the cells of the others', () => {
		expect(xml('<menclose notation="updiagonalstrike"><mi>b</mi></menclose>')).toContain(
			'<m:strikeBLTR m:val="1"/>',
		);
		const table = xml(
			'<mtable><mtr><mtd><mn>1</mn></mtd><mtd><mn>2</mn></mtd></mtr><mtr><mtd/></mtr></mtable>',
		);
		expect(table.match(/<m:mr>/gu)).toHaveLength(2);
		expect(table.match(/<m:e\/?>/gu)).toHaveLength(4);
	});

	it('is what the equation renderer draws', () => {
		const omml = convertMathmlToOmml(math('<msup><mi>x</mi><mn>2</mn></msup>'))!;
		expect(convertOmmlToMathMl(omml)).toContain(
			'<msup><mrow><mi>x</mi></mrow><mrow><mn>2</mn></mrow></msup>',
		);
	});

	it('refuses a formula over its limits, whose text is still there', () => {
		const wide = math('<mtable><mtr>' + '<mtd><mi>x</mi></mtd>'.repeat(65) + '</mtr></mtable>');
		expect(convertMathmlToOmml(wide)).toBeUndefined();
		expect(mathmlText(wide)).toBe(Array.from({ length: 65 }, () => 'x').join(' '));
		const spanning = math(
			'<mtable><mtr><mtd columnspan="99999999"><mi>a</mi></mtd></mtr></mtable>',
		);
		expect(convertMathmlToOmml(spanning)).toBeUndefined();
		expect(mathmlText(spanning)).toBe('a');
		expect(convertMathmlToOmml(math('<mrow>'.repeat(200) + '<mi>x</mi>'))).toBeUndefined();
		expect(convertMathmlToOmml(math(`<mi>${'x'.repeat(262_145)}</mi>`))).toBeUndefined();
	});
});
