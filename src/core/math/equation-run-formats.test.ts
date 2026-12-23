import { describe, expect, it } from 'vitest';
import { equationReadOnlyReason } from './equation-parts';
import { editableEquation, writeEditedEquation } from './linear-format';

const NS =
	'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const run = (text: string, word = '', math = '') =>
	`<m:r>${math && `<m:rPr>${math}</m:rPr>`}${word && `<w:rPr>${word}</w:rPr>`}<m:t>${text}</m:t></m:r>`;
const math = (content: string) => `<m:oMath ${NS}>${content}</m:oMath>`;
const RED = '<w:color w:val="FF0000"/>';
const BOLD = '<m:sty m:val="b"/>';

/** The equation's markup, without namespaces, after its text is replaced by `edit`. */
function edited(source: string, edit?: (text: string) => string, linear = false) {
	const equation = editableEquation(source, 'unicode');
	if (!equation) return undefined;
	const { text, frame } = equation;
	const written = writeEditedEquation({
		text: edit?.(text) ?? text,
		format: 'unicode',
		display: false,
		linear,
		frame,
	});
	return written?.replace(/ xmlns:\w+="[^"]*"/g, '');
}
const body = (content: string) => `<m:oMath>${content}</m:oMath>`;

describe('equations with runs formatted differently', () => {
	const fraction = (num: string, den = run('c')) =>
		`<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;
	const source = fraction(run('a+') + run('b', RED));

	it('are rebuilt as they were when nothing changed', () => {
		expect(editableEquation(math(source), 'unicode')?.text).toBe('(a+b)/c');
		expect(edited(math(source))).toBe(body(source));
		expect(edited(math(run('x') + run('y', RED) + run('z')))).toBe(
			body(run('x') + run('y', RED) + run('z')),
		);
	});

	it('keep each character’s format through edits before, between and after', () => {
		expect(edited(math(source), () => '(2a+b)/(cd)')).toBe(
			body(fraction(run('2a+') + run('b', RED), run('cd'))),
		);
		// New text takes the format of the character before it.
		expect(edited(math(source), () => '(a+bx)/c')).toBe(body(fraction(run('a+') + run('bx', RED))));
		expect(edited(math(source), () => 'b/c')).toBe(body(fraction(run('b', RED))));
	});

	it('keep bold math styles the notation cannot spell', () => {
		const bold = run('v', '<w:b/>', BOLD) + run('=a');
		expect(edited(math(bold), (text) => text + '+1')).toBe(
			body(run('v', '<w:b/>', BOLD) + run('=a+1')),
		);
		// Every run the same is no exception.
		expect(edited(math(run('v', '', BOLD)))).toBe(body(run('v', '', BOLD)));
	});

	it('can be shown in Linear with bold math styles and read back', () => {
		const written = edited(math(fraction(run('a', '', BOLD))), undefined, true)!;
		expect(written).toContain(run('a', '', BOLD));
		const again = editableEquation(written.replace('<m:oMath>', `<m:oMath ${NS}>`), 'unicode');
		expect(again).toMatchObject({ text: 'a/c', linear: true });
	});

	it('keep script, upright and italic math styles', () => {
		const real = run('R', '', '<m:scr m:val="double-struck"/><m:sty m:val="p"/>');
		const upright = run('d', '', '<m:sty m:val="p"/>');
		const source = run('x∈') + real + run('+') + upright + run('x');
		expect(edited(math(source))).toBe(body(source));
		expect(edited(math(source), (text) => text + 'y')).toBe(
			body(run('x∈') + real + run('+') + upright + run('xy')),
		);
	});

	it('does not spread the upright name of a function to the text after it', () => {
		const name = run('sin', '', '<m:sty m:val="p"/>');
		const source = `<m:func><m:fName>${name}</m:fName><m:e>${run('x', '', BOLD)}</m:e></m:func>`;
		const equation = editableEquation(math(source), 'unicode')!;
		const looks = equation.frame.characters!.formats.map((format) => format.math?.style);
		expect(looks).toEqual([undefined, undefined, undefined, 'b']);
		expect(edited(math(source))).toBe(body(source));
	});

	it('leaves normal text with a bold math style read-only', () => {
		const both = math(run('a', '', `<m:nor/>${BOLD}`));
		expect(editableEquation(both, 'unicode')).toBeUndefined();
	});

	it('can be shown in Linear and stay read-only when a run holds more than text', () => {
		expect(edited(math(source), undefined, true)).toContain(run('b', RED));
		const symbol = math(run('a') + `<m:r><w:rPr>${RED}</w:rPr><w:br/><m:t>b</m:t></m:r>`);
		expect(editableEquation(symbol, 'unicode')).toBeUndefined();
	});

	it('stay read-only past the length that can be matched, and say why', () => {
		const long = math(run('a'.repeat(1000)) + run('b', RED));
		expect(editableEquation(long, 'unicode')).toBeUndefined();
		expect(equationReadOnlyReason(long, 'unicode')).toBe('formatting');
	});
});
