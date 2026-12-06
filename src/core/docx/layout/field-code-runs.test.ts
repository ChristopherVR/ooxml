import { describe, expect, it } from 'vitest';
import { createDocument, type DocumentModel, type Paragraph, type TextRun } from '../index';
import { adaptDocumentModel } from './adapter';
import { fieldCodeKey, withFieldCodeRuns, type FieldCodeDisplay } from './field-code-runs';
import type { LayoutParagraph } from './input';

const complex = (instr: string, result: TextRun[]): TextRun[] => [
	{ text: '', fieldChar: 'begin' },
	{ text: '', fieldCode: ` ${instr} ` },
	{ text: '', fieldChar: 'separate' },
	...result.map((run) => ({ ...run, field: { instr } })),
	{ text: '', fieldChar: 'end' },
];

function drawn(paragraph: Paragraph, display: FieldCodeDisplay): string {
	const model: DocumentModel = { ...createDocument(), blocks: [paragraph] };
	const input = withFieldCodeRuns(adaptDocumentModel(model), model, display);
	const block = input.sections[0]!.blocks[0] as LayoutParagraph;
	return block.runs
		.filter((run) => !run.hidden && !run.synthetic)
		.map((run) => run.text)
		.join('');
}

describe('Toggle Field Codes in the layout', () => {
	const paragraph: Paragraph = {
		type: 'paragraph',
		id: 'p',
		runs: [
			{ text: 'Page ' },
			...complex('PAGE \\* MERGEFORMAT', [{ text: '3' }]),
			{ text: ' by ' },
			{ text: 'Ada', field: { instr: 'AUTHOR', simple: true }, fieldInstanceId: 's1' },
		],
	};

	it('shows every code with Alt+F9 and every result without it', () => {
		expect(drawn(paragraph, {})).toBe('Page 3 by Ada');
		expect(drawn(paragraph, { all: true })).toBe('Page { PAGE \\* MERGEFORMAT } by { AUTHOR }');
	});

	it('shows the code of the fields toggled one by one (Shift+F9), and the result of the others', () => {
		const page = fieldCodeKey('p', 5);
		expect(drawn(paragraph, { toggled: new Set([page]) })).toBe(
			'Page { PAGE \\* MERGEFORMAT } by Ada',
		);
		expect(drawn(paragraph, { all: true, toggled: new Set([page]) })).toBe('Page 3 by { AUTHOR }');
	});

	it('shows a nested field as code inside the code of its field', () => {
		const nested: Paragraph = {
			type: 'paragraph',
			id: 'n',
			runs: [
				{ text: '', fieldChar: 'begin' },
				{ text: '', fieldCode: ' IF ' },
				{ text: '', fieldChar: 'begin' },
				{ text: '', fieldCode: ' PAGE ' },
				{ text: '', fieldChar: 'separate' },
				{ text: '', fieldCode: '1' },
				{ text: '', fieldChar: 'end' },
				{ text: '', fieldCode: ' = 1 "first" "other" ' },
				{ text: '', fieldChar: 'separate' },
				{ text: 'first', field: { instr: 'IF  = 1 "first" "other"' } },
				{ text: '', fieldChar: 'end' },
			],
		};
		expect(drawn(nested, {})).toBe('first');
		expect(drawn(nested, { all: true })).toBe('{ IF { PAGE } = 1 "first" "other" }');
	});
});
