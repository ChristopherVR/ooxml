import { convertLatexToOmml, convertOmmlToMathMl, parseOmml } from '../../../math/index';
import { buildUpEquation, unicodeMathToLatex } from '../../../math/equation-tools';
import { editableEquation } from '../../../math/linear-format';
import { convertMathmlToOmml, mathmlText } from '../../../math/mathml-to-omml';
import { htmlToDrawingParagraphs } from '../../../drawingml/html-text-paste';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		name: 'a stray closing brace terminates malformed LaTeX parsing',
		limits: { ms: 1500, heapMb: 128 },
		run: () => {
			try {
				convertLatexToOmml('}');
			} catch (error) {
				return error instanceof Error ? error.message : 'unknown error';
			}
		},
		expected: 'Unexpected closing brace',
	},
	{
		name: 'an oversized Office Math run is refused before adaptation',
		limits: { ms: 1500, heapMb: 128 },
		run: () => {
			const text = 'x'.repeat(262_145);
			try {
				parseOmml(
					`<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>${text}</m:t></m:r></m:oMath>`,
				);
			} catch (error) {
				return error instanceof Error ? error.message : 'unknown error';
			}
		},
		expected: 'OMML exceeds the size limit',
	},
	{
		name: 'deeply nested linear format input is refused instead of exhausting the stack',
		limits: { ms: 1500, heapMb: 128 },
		run: () => {
			const text = '('.repeat(16_000) + '〖'.repeat(16_000) + '√∑'.repeat(8_000);
			const built = buildUpEquation(text, 'unicode', false);
			try {
				unicodeMathToLatex(text);
			} catch (error) {
				return `${built === undefined}: ${error instanceof Error ? error.constructor.name : 'unknown'}`;
			}
		},
		expected: 'true: Error',
	},
	{
		// Each edited structure is compared with every source one, so their number is capped.
		name: 'an equation with too many formatted structures stays read-only',
		limits: { ms: 5000, heapMb: 256 },
		run: () => {
			const structure =
				'<m:f><m:fPr><m:ctrlPr><w:rPr><w:b/></w:rPr></m:ctrlPr></m:fPr><m:num/><m:den/></m:f>';
			const omml = `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${structure.repeat(2_000)}</m:oMath>`;
			return editableEquation(omml, 'unicode') !== undefined;
		},
		expected: false,
	},
	{
		// The name stands in a CSS string inside an attribute: neither may end early.
		name: 'the font name of an equation run stays in its CSS string and attribute',
		limits: { ms: 1500, heapMb: 128 },
		run: () =>
			convertOmmlToMathMl({
				'm:r': {
					'm:rPr': { 'm:nor': {} },
					'w:rPr': { 'w:rFonts': { '@_w:ascii': `A', B" title="C` } },
					'm:t': 'x',
				},
			}).match(/<mi[^>]*>/u)?.[0],
		expected: `<mi mathvariant="normal" style="font-family: 'A, B title=C'">`,
	},
	{
		// From the clipboard of a web page: nesting, operators without an end, and a table whose short
		// rows are all filled up to the width of one.
		name: 'hostile MathML is refused, and is pasted as its text',
		limits: { ms: 3000, heapMb: 256 },
		run: () =>
			[
				'<mrow>'.repeat(30_000),
				`${'<mo>(</mo>'.repeat(9_000)}<mi>x</mi>`,
				`${'<mo>∑</mo>'.repeat(9_000)}<mi>x</mi>`,
				`<mtable><mtr>${'<mtd/>'.repeat(5_000)}</mtr>${'<mtr/>'.repeat(5_000)}</mtable>`,
				`${'<a>'.repeat(120)}${'</b>'.repeat(25_000)}`,
				'<mtable><mtr><mtd columnspan="99999999" rowspan="99999999"/></mtr></mtable>',
			].map((content) => {
				const formula = `<math>${content}</math>`;
				return [convertMathmlToOmml(formula) === undefined, mathmlText(formula).length];
			}),
		expected: [
			[true, 0],
			[true, 18_001],
			[true, 18_001],
			[true, 0],
			[true, 0],
			[true, 0],
		],
	},
	{
		// Each start looks for its end, which none of them has.
		name: 'formulas and marked text without an end are read in linear time',
		limits: { ms: 3000, heapMb: 256 },
		run: () => {
			const formulas = '<m:math>'.repeat(40_000);
			const marked = `<math><mi>${'<![CDATA['.repeat(25_000)}</mi></math>`;
			return [
				htmlToDrawingParagraphs(formulas, undefined, { math: true }).paragraphs.length,
				convertMathmlToOmml(marked) === undefined || mathmlText(marked).length > 0,
			];
		},
		expected: [0, true],
	},
];
