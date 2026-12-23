import { describe, expect, it } from 'vitest';
import { MAX_CONTROL_STRUCTURES } from './equation-control-formats';
import { equationReadOnlyReason } from './equation-parts';
import { editableEquation, writeEditedEquation } from './linear-format';

const NS =
	'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const math = (content: string) => `<m:oMath ${NS}>${content}</m:oMath>`;
const run = (text: string) => `<m:r><m:t>${text}</m:t></m:r>`;
const color = (value: string) => `<w:rPr><w:color w:val="${value}"/></w:rPr>`;
const [RED, BLUE] = [color('FF0000'), color('0000FF')];
const fraction = (num: string, den: string, control: string) =>
	`<m:f><m:fPr><m:ctrlPr>${control}</m:ctrlPr></m:fPr><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;

function edited(source: string, edit: (text: string) => string = (text) => text) {
	const equation = editableEquation(math(source), 'unicode')!;
	return writeEditedEquation({
		text: edit(equation.text),
		format: 'unicode',
		display: false,
		linear: false,
		frame: equation.frame,
	})?.replace(/ xmlns:\w+="[^"]*"/g, '');
}
const body = (content: string) => `<m:oMath>${content}</m:oMath>`;

describe('equations with formatted control characters', () => {
	const two = fraction(run('a'), run('b'), RED) + run('+') + fraction(run('c'), run('d'), BLUE);

	it('are rebuilt as they were, each structure with its own format', () => {
		expect(edited(two)).toBe(body(two));
		const nested = fraction(fraction(run('a'), run('b'), BLUE), run('c'), RED);
		expect(edited(nested)).toBe(body(nested));
	});

	it('keep the format of a structure when another is added or removed before it', () => {
		expect(edited(two, () => 'c/d')).toBe(body(fraction(run('c'), run('d'), BLUE)));
		const wrapped = edited(fraction(run('a'), run('b'), BLUE), () => '(a/b)/c')!;
		// The inner fraction is the old one; the new one around it takes the first format.
		expect(wrapped.split(BLUE)).toHaveLength(3);
		expect(edited(two, () => 'x/y+a/b+c/d')).toBe(
			body(
				[
					fraction(run('x'), run('y'), RED),
					run('+'),
					fraction(run('a'), run('b'), RED),
					run('+'),
					fraction(run('c'), run('d'), BLUE),
				].join(''),
			),
		);
	});

	it('are not shown in Linear, which has nowhere to keep the formats', () => {
		const equation = editableEquation(math(two), 'unicode')!;
		expect(equation.canLinear).toBe(false);
		expect(
			writeEditedEquation({ ...equation, format: 'unicode', display: false, linear: true }),
		).toBeUndefined();
	});

	it('stay read-only when an argument carries the format or there are too many', () => {
		const argument = math(
			`<m:f><m:num>${run('a')}<m:ctrlPr>${RED}</m:ctrlPr></m:num><m:den>${run('b')}</m:den></m:f>`,
		);
		const many = math(fraction(run('a'), run('b'), RED).repeat(MAX_CONTROL_STRUCTURES + 1));
		for (const source of [argument, many]) {
			expect(editableEquation(source, 'unicode')).toBeUndefined();
			expect(equationReadOnlyReason(source, 'unicode')).toBe('formatting');
		}
	});
});
