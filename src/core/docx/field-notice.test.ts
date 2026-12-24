import { describe, expect, it } from 'vitest';
import { fieldNamesIn, fieldNotice } from './field-notice';
import type { Block, TextRun } from './model';

const complex = (instr: string): TextRun[] => [
	{ text: '', fieldChar: 'begin' },
	{ text: '', fieldCode: ` ${instr} ` },
	{ text: '', fieldChar: 'separate' },
	{ text: 'saved', field: { instr } },
	{ text: '', fieldChar: 'end' },
];
const story = (...runs: TextRun[]): Block[] => [{ type: 'paragraph', id: 'p', runs }];

describe('fieldNotice', () => {
	it('says nothing when every field updates as in Word', () => {
		const body = story(
			...complex('PAGE'),
			...complex('DATE'),
			...complex('HYPERLINK "https://a.test"'),
			...complex('MERGEFIELD Name'),
			...complex('= 2 * 3'),
			...complex('=SUM(ABOVE)'),
			{ text: 'Ada', field: { instr: 'AUTHOR', simple: true } },
		);
		expect(fieldNotice([body])).toBeUndefined();
	});

	it('names the fields whose saved result stays, in any story', () => {
		const body = story(
			...complex('NUMWORDS'),
			...complex('AUTOTEXT Signature'),
			...complex('INCLUDETEXT "c:\\a.docx"'),
			...complex('=FOO(1)'),
		);
		const footer = story({ text: 'a.docx', field: { instr: 'FILENAME \\p', simple: true } });
		expect(fieldNotice([body, footer])).toBe(
			'Some fields keep the result Word last saved when updated: INCLUDETEXT (their source is outside the document); = (formulas the editor cannot evaluate), AUTOTEXT (not recalculated by this editor).',
		);
	});

	it('names USERINITIALS only when the field does not give the initials itself', () => {
		const known = [...complex('TEMPLATE'), ...complex('USERNAME'), ...complex('USERINITIALS "AL"')];
		expect(fieldNotice([story(...known)])).toBeUndefined();
		expect(fieldNotice([story(...known, ...complex('USERINITIALS'))])).toContain(
			'updated: USERINITIALS (their source is outside the document).',
		);
	});

	it('reads the name of a field spanning paragraphs and of a nested field', () => {
		const blocks: Block[] = [
			{
				type: 'paragraph',
				id: 'a',
				runs: [
					{ text: '', fieldChar: 'begin' },
					{ text: '', fieldCode: ' TOC \\o "1-3" ' },
					{ text: '', fieldChar: 'separate' },
					{ text: 'Entry' },
				],
			},
			{
				type: 'paragraph',
				id: 'b',
				runs: [
					{ text: '', fieldChar: 'begin' },
					{ text: '', fieldCode: ' IF ' },
					...complex('SECTION'),
					{ text: '', fieldCode: ' = 1 "a" "b" ' },
					{ text: '', fieldChar: 'end' },
					{ text: '', fieldChar: 'end' },
				],
			},
		];
		expect([...fieldNamesIn([blocks])].sort()).toEqual(['IF', 'SECTION', 'TOC']);
	});
});
