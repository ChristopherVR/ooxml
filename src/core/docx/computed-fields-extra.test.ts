import { describe, expect, it } from 'vitest';
import { computedFields } from './computed-fields';
import { refreshComputedFields } from './field-updates';
import { docInfoFieldResult } from './doc-property-field';
import { compareFieldResult, ifFieldResult, quoteFieldResult } from './conditional-field';
import { DOLLAR_TEXT_RANGE_ERROR, ZERO_DIVIDE_ERROR, formulaFieldResult } from './formula-field';
import { formatMergeNumber } from './mail-merge/number-picture';
import type { DocumentModel, Paragraph } from './model';

const para = (id: string, instr: string, cached = 'stale'): Paragraph => ({
	type: 'paragraph',
	id,
	runs: [
		{ text: '', fieldChar: 'begin' },
		{ text: '', fieldCode: ` ${instr} ` },
		{ text: '', fieldChar: 'separate' },
		{ text: cached },
		{ text: '', fieldChar: 'end' },
	],
});

const emptyModel = (
	blocks: DocumentModel['blocks'],
	properties?: DocumentModel['properties'],
): DocumentModel => ({
	blocks,
	page: {
		width: 816,
		height: 1056,
		marginTop: 96,
		marginRight: 96,
		marginBottom: 96,
		marginLeft: 96,
	},
	warnings: [],
	...(properties ? { properties } : {}),
});

describe('Word document-information fields (AUTHOR, TITLE, SUBJECT, etc.)', () => {
	const props = {
		core: {
			creator: 'Ada Lovelace',
			title: 'Analytical Engine',
			subject: 'Computing',
			keywords: 'math, engine',
			description: 'Draft notes',
			lastModifiedBy: 'Charles Babbage',
			revision: '4',
			created: '2026-05-01T10:30:00Z',
			modified: '2026-06-15T12:00:00Z',
			lastPrinted: '2026-06-16T08:00:00Z',
		},
		app: {},
		custom: [],
	};

	it('resolves built-in document-information fields and applies formatting switches', () => {
		expect(docInfoFieldResult('AUTHOR', props)).toBe('Ada Lovelace');
		expect(docInfoFieldResult('AUTHOR \\* UPPER', props)).toBe('ADA LOVELACE');
		expect(docInfoFieldResult('AUTHOR "Grace Hopper"', props)).toBe('Grace Hopper');
		expect(docInfoFieldResult('TITLE', props)).toBe('Analytical Engine');
		expect(docInfoFieldResult('SUBJECT', props)).toBe('Computing');
		expect(docInfoFieldResult('KEYWORDS', props)).toBe('math, engine');
		expect(docInfoFieldResult('COMMENTS', props)).toBe('Draft notes');
		expect(docInfoFieldResult('LASTSAVEDBY', props)).toBe('Charles Babbage');
		expect(docInfoFieldResult('REVNUM', props)).toBe('4');
		expect(docInfoFieldResult('CREATEDATE \\@ "yyyy-MM-dd"', props)).toBe('2026-05-01');
		expect(docInfoFieldResult('SAVEDATE \\@ "yyyy-MM-dd"', props)).toBe('2026-06-15');
		expect(docInfoFieldResult('PRINTDATE \\@ "yyyy-MM-dd"', props)).toBe('2026-06-16');
		// Date fields without \@ keep their saved result.
		expect(docInfoFieldResult('CREATEDATE', props)).toBeUndefined();
	});
});

describe('Word IF field', () => {
	it('evaluates numeric, string, and wildcard comparisons', () => {
		expect(ifFieldResult('IF 10 > 2 "yes" "no"')).toBe('yes');
		expect(ifFieldResult('IF 2 > 10 "yes" "no"')).toBe('no');
		expect(ifFieldResult('IF 5 = 5 "equal"')).toBe('equal');
		expect(ifFieldResult('IF 5 <> 5 "diff"')).toBe('');
		expect(ifFieldResult('IF "apple" = "app*" "match" "miss"')).toBe('match');
		expect(ifFieldResult('IF "cat" = "c?t" "ok" "no"')).toBe('ok');
		expect(ifFieldResult('IF "cat" <> "dog" "different" "same" \\* UPPER')).toBe('DIFFERENT');
	});

	// Word 16 Fields.Update results (#689).
	it('reads IF expression trueText falseText without an operator (#689)', () => {
		expect(ifFieldResult('IF "lorem" "yes" "no"')).toBe('yes');
		expect(ifFieldResult('IF "" "yes" "no"')).toBe('no');
		expect(ifFieldResult('IF " " "yes" "no"')).toBe('yes');
		expect(ifFieldResult('IF "0" "yes" "no"')).toBe('yes');
		expect(ifFieldResult('IF lorem "yes" "no"')).toBe('yes');
		expect(ifFieldResult('IF -1 "yes" "no"')).toBe('yes');
		expect(ifFieldResult('IF "lorem" "yes" "no" "extra"')).toBe('yes');
		expect(ifFieldResult('IF "" "yes"')).toBe('');
		expect(ifFieldResult('IF "lorem"')).toBe('');
		expect(ifFieldResult('IF "lorem" "yes" "no" \\* Upper')).toBe('YES');
		// An operator still makes a comparison, quoted or not; a missing true text is empty.
		expect(ifFieldResult('IF 1 = 1')).toBe('');
		expect(ifFieldResult('IF "a" "=" "a" "yes" "no"')).toBe('yes');
		// Word's "Unknown op code" error: an unquoted expression starting with a digit.
		expect(ifFieldResult('IF 0 "yes" "no"')).toBeUndefined();
		expect(ifFieldResult('IF 0abc "yes" "no"')).toBeUndefined();
		expect(ifFieldResult('IF 1.5 "yes" "no"')).toBeUndefined();
	});

	it('returns undefined for malformed or unsupported IF instructions', () => {
		expect(ifFieldResult('IF 1 == 1 "a" "b"')).toBeUndefined();
		expect(ifFieldResult('IF')).toBeUndefined();
		expect(ifFieldResult('IF "a" =')).toBeUndefined();
		expect(ifFieldResult('IF 1 = 1 "1" "0" \\# "0.00"')).toBeUndefined();
	});
});

describe('Word = formula field', () => {
	it('evaluates arithmetic, precedence, comparisons, functions, and \\* formats', () => {
		expect(formulaFieldResult('= 2 + 3 * 4')).toBe('14');
		expect(formulaFieldResult('=(2+3)*4')).toBe('20');
		expect(formulaFieldResult('= -5 + 2^3')).toBe('3');
		expect(formulaFieldResult('= 50% * 80')).toBe('40');
		expect(formulaFieldResult('= SUM(10, 20, 30)')).toBe('60');
		expect(formulaFieldResult('= AVERAGE(2, 4, 6)')).toBe('4');
		expect(formulaFieldResult('= ROUND(3.14159, 2)')).toBe('3.14');
		expect(formulaFieldResult('= IF(3 > 2, MAX(1, 9), MIN(1, 9))')).toBe('9');
		expect(formulaFieldResult('= MOD(10, 3)')).toBe('1');
		expect(formulaFieldResult('= AND(1, NOT(0))')).toBe('1');
		expect(formulaFieldResult('= 42 \\* ROMAN')).toBe('XLII');
	});

	it.each([
		['23.45 \\* DollarText', 'twenty-three and 45/100'],
		['23.45 \\* DollarText \\* Caps', 'Twenty-Three And 45/100'],
		['1.005 \\* DollarText', 'one and 01/100'],
		['1.995 \\* DollarText', 'one and 00/100'],
		['-0.04 \\* DollarText', 'zero and 04/100'],
		['-1.25 \\* DollarText \\* Upper', DOLLAR_TEXT_RANGE_ERROR.toUpperCase()],
		['0.00000001 \\* DollarText', 'zero and 00/100'],
		[
			'999999.999 \\* DollarText',
			'nine hundred ninety-nine thousand nine hundred ninety-nine and 00/100',
		],
		['1000000.25 \\* DollarText', DOLLAR_TEXT_RANGE_ERROR],
		['1234.58 \\# "#,##0" \\* DollarText', 'one thousand two hundred thirty-four and 58/100'],
	] as const)('matches native English Word when updating %s', (instruction, expected) => {
		expect(formulaFieldResult('= ' + instruction)).toBe(expected);
	});

	it('reports zero divide, applies \\# pictures and needs the table for its references', () => {
		expect(formulaFieldResult('= 10 / 0')).toBe(ZERO_DIVIDE_ERROR);
		expect(formulaFieldResult('= SUM(ABOVE)')).toBeUndefined();
		expect(formulaFieldResult('= A1 + B1')).toBeUndefined();
		expect(formulaFieldResult('= A1 + B1', (name) => (name === 'A1' ? [2] : [3]))).toBe('5');
		expect(formulaFieldResult('= 10 / 4 \\# "0.00"')).toBeUndefined();
		expect(formulaFieldResult('= 10 / 4 \\# "0.00"', undefined, formatMergeNumber)).toBe('2.50');
	});
});

describe('computedFields and refreshComputedFields integration', () => {
	it('keeps local language and old errors on save and writes a bold range error on an explicit update', () => {
		const foreign = para('foreign', '= 23.45 \\* DollarText', 'vingt-trois et 45/100');
		foreign.runs[0]!.language = 'fr-FR';
		const invalid = para('invalid', '= -1.5 \\* DollarText', 'previous result');
		const model = emptyModel([foreign, invalid]);
		const options = { from: 0, instr: '= 23.45 \\* DollarText' };
		expect(computedFields(model, { errors: true }).result(options, foreign)).toBeUndefined();
		expect(
			(refreshComputedFields(model, { body: true }).blocks[0] as Paragraph).runs[3]?.text,
		).toBe('vingt-trois et 45/100');
		const invalidOptions = { from: 0, instr: '= -1.5 \\* DollarText' };
		expect(computedFields(model).result(invalidOptions, invalid)).toBeUndefined();
		expect(computedFields(model, { errors: true }).result(invalidOptions, invalid)).toEqual({
			text: DOLLAR_TEXT_RANGE_ERROR,
			bold: true,
		});
	});

	it('evaluates AUTHOR, IF, and = in body and keeps errors suppressed unless requested', () => {
		const pAuthor = para('p1', 'AUTHOR');
		const pIf = para('p2', 'IF 3 >= 3 "pass" "fail"');
		const pEq = para('p3', '=6*7');
		const pDiv = para('p4', '=1/0', 'old');
		const model = emptyModel([pAuthor, pIf, pEq, pDiv], { creator: 'Katherine Johnson' });

		const fields = computedFields(model);
		expect(fields.result({ from: 0, instr: 'AUTHOR' }, pAuthor)).toEqual({
			text: 'Katherine Johnson',
		});
		expect(fields.result({ from: 0, instr: '=1/0' }, pDiv)).toBeUndefined();
		expect(
			computedFields(model, { errors: true }).result({ from: 0, instr: '=1/0' }, pDiv),
		).toEqual({ text: ZERO_DIVIDE_ERROR });

		const refreshed = refreshComputedFields(model, { body: true });
		expect((refreshed.blocks[0] as Paragraph).runs[3]?.text).toBe('Katherine Johnson');
		expect((refreshed.blocks[1] as Paragraph).runs[3]?.text).toBe('pass');
		expect((refreshed.blocks[2] as Paragraph).runs[3]?.text).toBe('42');
		expect((refreshed.blocks[3] as Paragraph).runs[3]?.text).toBe('old');
	});
});

describe('Word COMPARE and QUOTE fields', () => {
	it('keeps the result of a formula over a nested field, whose code leaves the nested result out', () => {
		// 3319: `= {NUMPAGES} - 2` in a footer read as `= - 2`; each save wrote -2 over Word's 1.
		const nested: Paragraph = {
			type: 'paragraph',
			id: 'f',
			runs: [
				{ text: '', fieldChar: 'begin' },
				{ text: '', fieldCode: ' = ' },
				{ text: '', fieldChar: 'begin' },
				{ text: '', fieldCode: ' NUMPAGES ' },
				{ text: '', fieldChar: 'separate' },
				{ text: '', fieldCode: '3' },
				{ text: '', fieldChar: 'end' },
				{ text: '', fieldCode: ' - 2 ' },
				{ text: '', fieldChar: 'separate' },
				{ text: '1' },
				{ text: '', fieldChar: 'end' },
			],
		};
		const model = emptyModel([nested]);
		expect(computedFields(model).result({ from: 0, instr: '=  - 2' }, nested)).toBeUndefined();
		expect((refreshComputedFields(model).blocks[0] as Paragraph).runs[9]?.text).toBe('1');
	});

	it('compares as IF does, giving 1 or 0', () => {
		expect(compareFieldResult('COMPARE 3 >= 2')).toBe('1');
		expect(compareFieldResult('COMPARE "apple" = "a*"')).toBe('1');
		expect(compareFieldResult('COMPARE "apple" <> "a*"')).toBe('0');
		expect(compareFieldResult('COMPARE 1 = 2 \\* CardText')).toBe('zero');
		expect(compareFieldResult('COMPARE 1 ~ 2')).toBeUndefined();
		expect(compareFieldResult('COMPARE 1 =')).toBeUndefined();
	});

	it('quotes its text with the text formats applied', () => {
		expect(quoteFieldResult('QUOTE "Hello world"')).toBe('Hello world');
		expect(quoteFieldResult('QUOTE "draft" \\* Upper')).toBe('DRAFT');
		expect(quoteFieldResult('QUOTE')).toBeUndefined();
	});

	it('are computed by an update, unless they hold a nested field, and kept otherwise', () => {
		const nested: Paragraph = {
			type: 'paragraph',
			id: 'n',
			runs: [
				{ text: '', fieldChar: 'begin' },
				{ text: '', fieldCode: ' QUOTE ' },
				{ text: '', fieldChar: 'begin' },
				{ text: '', fieldCode: ' PAGE ' },
				{ text: '', fieldChar: 'separate' },
				{ text: '', fieldCode: '1' },
				{ text: '', fieldChar: 'end' },
				{ text: '', fieldChar: 'separate' },
				{ text: 'cached' },
				{ text: '', fieldChar: 'end' },
			],
		};
		const compare = para('c', 'COMPARE 2 > 1', 'typed');
		const quote = para('q', 'QUOTE "kept text"', 'typed');
		const model = emptyModel([compare, quote, nested]);
		const update = computedFields(model, { errors: true });
		expect(update.result({ from: 0, instr: 'COMPARE 2 > 1' }, compare)).toEqual({ text: '1' });
		expect(update.result({ from: 0, instr: 'QUOTE "kept text"' }, quote)).toEqual({
			text: 'kept text',
		});
		expect(update.result({ from: 0, instr: 'QUOTE' }, nested)).toBeUndefined();
		// The layout and a save keep what Word last showed, as Word does until an update.
		expect(computedFields(model).result({ from: 0, instr: 'QUOTE "x"' }, quote)).toBeUndefined();
		const refreshed = refreshComputedFields(model, { body: true });
		expect((refreshed.blocks[0] as Paragraph).runs[3]?.text).toBe('typed');
		expect((refreshed.blocks[1] as Paragraph).runs[3]?.text).toBe('typed');
	});
});
