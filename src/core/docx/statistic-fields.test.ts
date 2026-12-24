import { describe, expect, it } from 'vitest';
import { computedFields } from './computed-fields';
import { countWordsAsWord, fieldStatistics } from './document-stats';
import type { DocumentModel, Paragraph, TextRun } from './model';

const field = (instr: string, cached = 'saved'): TextRun[] => [
	{ text: '', fieldChar: 'begin' },
	{ text: '', fieldCode: ` ${instr} ` },
	{ text: '', fieldChar: 'separate' },
	{ text: cached, field: { instr } },
	{ text: '', fieldChar: 'end' },
];
const paragraph = (id: string, ...runs: TextRun[]): Paragraph => ({ type: 'paragraph', id, runs });
const model = (
	blocks: DocumentModel['blocks'],
	extra: Partial<DocumentModel> = {},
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
	...extra,
});

describe("Word's word and character counts", () => {
	// Each case measured in Word 16 with Range.ComputeStatistics (words, characters).
	it.each([
		['Hello world', 2, 10],
		['an e-mail address', 3, 15],
		['hello,world and more', 3, 18],
		['one - two', 3, 7],
		['one – two', 2, 7],
		['a — b', 2, 3], // em-dash: intended
		['a • b', 2, 3],
		['a & b', 3, 3],
		['12 345 6.5', 3, 8],
		["don't stop", 2, 9],
		['(x) y', 2, 4],
		['a ... b', 3, 5],
		['a\tb', 2, 2],
		['a\u00a0b', 2, 2],
		['a\u1680b', 1, 3],
		['a\u2000b', 1, 3],
		['a\u2003b', 1, 3],
		['a\u2005b', 2, 2],
		['a\u2007b', 1, 3],
		['a\u2009b', 1, 3],
		['a\u200ab', 1, 3],
		['a\u202fb', 1, 3],
		['a\u205fb', 1, 3],
		['a\u3000b', 2, 2],
		['日本語 text', 4, 7],
		['中文abc', 3, 5],
		['あい b', 3, 3],
	])('%j has %i words and %i characters', (text, words, characters) => {
		expect(countWordsAsWord(text)).toBe(words);
		expect(fieldStatistics(model([paragraph('p', { text })])).characters).toBe(characters);
	});
});

describe('NUMWORDS, NUMCHARS, SECTION, EDITTIME and FILENAME', () => {
	// Word 16: "alpha beta gamma", then "next" with NUMWORDS, then NUMCHARS gave 5 and 21 after
	// updates, counting the fields' own results but not their codes.
	const doc = () =>
		model(
			[
				paragraph('a', { text: 'alpha beta gamma' }),
				paragraph('w', { text: 'next' }, ...field('NUMWORDS', '5')),
				paragraph('c', ...field('NUMCHARS', '21')),
				paragraph('s', ...field('SECTION \\* roman')),
				paragraph('e', ...field('EDITTIME')),
				paragraph('f', ...field('FILENAME'), ...field('FILENAME \\p')),
			],
			{
				packageProperties: { core: {}, app: { totalTime: 42 }, custom: [] },
			} as Partial<DocumentModel>,
		);
	const pages = {
		numPages: 3,
		at: () => ({ page: '3', pageNumber: 3, sectionPages: 1, section: 2 }),
	};

	it('are computed by an update', () => {
		const m = doc();
		const fields = computedFields(m, { errors: true, pages, fileName: 'Report.docx' });
		const result = (index: number, instr: string, from = 0) =>
			fields.result({ from, instr }, m.blocks[index] as Paragraph)?.text;
		const counted = model(m.blocks.slice(0, 3));
		const counts = computedFields(counted, { errors: true });
		expect(
			counts.result({ from: 1, instr: 'NUMWORDS' }, counted.blocks[1] as Paragraph)?.text,
		).toBe('5');
		expect(
			counts.result({ from: 0, instr: 'NUMCHARS' }, counted.blocks[2] as Paragraph)?.text,
		).toBe('21');
		expect(result(3, 'SECTION \\* roman')).toBe('ii');
		expect(result(4, 'EDITTIME')).toBe('42');
		expect(result(5, 'FILENAME')).toBe('Report.docx');
		expect(result(5, 'FILENAME \\p', 5)).toBeUndefined();
	});

	it('keep their saved results in the layout and on save, as Word does until an update', () => {
		const m = doc();
		const fields = computedFields(m, { pages, fileName: 'Report.docx' });
		expect(fields.result({ from: 0, instr: 'NUMCHARS' }, m.blocks[2] as Paragraph)).toBeUndefined();
		expect(fields.result({ from: 0, instr: 'FILENAME' }, m.blocks[5] as Paragraph)).toBeUndefined();
	});

	it('compute TEMPLATE, USERNAME and USERINITIALS from what is known', () => {
		const m = model([paragraph('p')], {
			packageProperties: { core: {}, app: { template: 'Letter.dotx' }, custom: [] },
		} as Partial<DocumentModel>);
		const result = (instr: string, options: Parameters<typeof computedFields>[1]) =>
			computedFields(m, options).result({ from: 0, instr }, m.blocks[0] as Paragraph)?.text;
		const known = { errors: true, userName: 'Ada Lovelace' };
		expect(result('TEMPLATE', known)).toBe('Letter.dotx');
		expect(result('TEMPLATE \\* Upper', known)).toBe('LETTER.DOTX');
		expect(result('TEMPLATE \\p', known)).toBeUndefined();
		expect(result('USERNAME', known)).toBe('Ada Lovelace');
		expect(result('USERNAME \\* Upper \\* MERGEFORMAT', known)).toBe('ADA LOVELACE');
		expect(result('USERNAME "Grace Hopper"', known)).toBe('Grace Hopper');
		expect(result('USERNAME', { errors: true })).toBeUndefined();
		expect(result('USERNAME "Grace"', { errors: true })).toBe('Grace');
		// A name does not give the initials of Word's own setting.
		expect(result('USERINITIALS', known)).toBeUndefined();
		expect(result('USERINITIALS "GH" \\* Lower', known)).toBe('gh');
		// The layout and a save leave the saved results.
		for (const instr of ['TEMPLATE', 'USERNAME', 'USERINITIALS "GH"'])
			expect(result(instr, { userName: 'Ada Lovelace' })).toBeUndefined();
	});

	it('keep FILENAME without a file name from the host', () => {
		const m = doc();
		const fields = computedFields(m, { errors: true });
		expect(fields.result({ from: 0, instr: 'FILENAME' }, m.blocks[5] as Paragraph)).toBeUndefined();
	});
});
