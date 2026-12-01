import { describe, expect, it } from 'vitest';
import { convertOmmlToLatex, convertOmmlToMathMl, OMML_NAMESPACE, parseOmml } from './index';
import { drawEquation } from './omml-svg';

// A character read from an equation (`m:chr`, `m:begChr`, `m:endChr` val) is
// looked up in tables of known symbols; a name that is only a member of Object.prototype is an
// ordinary (unknown) character text.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];
const GARBAGE = /native code|\[object|undefined/u;
const run = '<m:r><m:t>x</m:t></m:r>';

const omml = (inner: string) =>
	parseOmml(`<m:oMath xmlns:m="${OMML_NAMESPACE}">${inner}</m:oMath>`);
const nary = (chr: string) =>
	`<m:nary><m:naryPr><m:chr m:val="${chr}"/></m:naryPr><m:sub>${run}</m:sub><m:sup>${run}</m:sup><m:e>${run}</m:e></m:nary>`;
const delimiter = (beg: string, end: string) =>
	`<m:d><m:dPr><m:begChr m:val="${beg}"/><m:endChr m:val="${end}"/></m:dPr><m:e>${run}</m:e></m:d>`;
const accent = (chr: string) =>
	`<m:acc><m:accPr><m:chr m:val="${chr}"/></m:accPr><m:e>${run}</m:e></m:acc>`;

const CASES: Record<string, (name: string) => string> = {
	nary: nary,
	'delimiter begin': (name) => delimiter(name, ')'),
	'delimiter end': (name) => delimiter('(', name),
	accent: accent,
};

describe('equation characters that name Object.prototype members', () => {
	it('still reads a real nary, delimiter and accent character', () => {
		expect(convertOmmlToMathMl(omml(nary('∑')))).toContain('∑');
		expect(convertOmmlToLatex(omml(nary('∑')))).toContain('\\sum');
		expect(convertOmmlToLatex(omml(accent('̂')))).toContain('\\hat');
	});

	for (const [label, build] of Object.entries(CASES)) {
		for (const name of PROTOTYPE_NAMES) {
			it(`MathML: ${label} ${name} is shown as that text`, () => {
				const markup = convertOmmlToMathMl(omml(build(name)));
				expect(markup).not.toMatch(GARBAGE);
				expect(markup).toContain(`<mo>${name}</mo>`);
			});

			it(`LaTeX: ${label} ${name} is not a function or object`, () => {
				const latex = convertOmmlToLatex(omml(build(name)));
				expect(latex).not.toMatch(GARBAGE);
				// The character is kept as text (escaped), not lost: `\\overset{}{x}` is the old result.
				expect(latex.replace(/[\\_{}]/gu, '')).toContain(name.replace(/_/gu, ''));
			});
		}
	}

	// Only the opening delimiter reaches a table lookup in the SVG layout.
	for (const name of PROTOTYPE_NAMES) {
		it(`SVG: delimiter begin ${name} still draws`, () => {
			const drawing = drawEquation(
				`<m:oMath xmlns:m="${OMML_NAMESPACE}">${delimiter(name, ')')}</m:oMath>`,
				16,
			);
			expect(drawing?.svg).toBeDefined();
			expect(drawing?.svg).not.toMatch(GARBAGE);
		});
	}
});
