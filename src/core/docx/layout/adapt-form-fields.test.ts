import { describe, expect, it } from 'vitest';
import type { DocumentModel, FormField, TextRun } from '../index';
import { adaptDocumentModel } from './adapter';
import type { LayoutParagraph } from './input';

const page = {
	width: 816,
	height: 1056,
	marginTop: 96,
	marginRight: 96,
	marginBottom: 96,
	marginLeft: 96,
};
const checkbox: FormField = { kind: 'checkbox', checkBox: { default: false, checked: true } };
const dropDown: FormField = { kind: 'dropDown', dropDown: { entries: ['New', 'Revised'] } };
const field = (formField: FormField, instr: string, result?: string): TextRun[] => [
	{ text: '', fieldChar: 'begin', formField },
	{ text: '', fieldCode: ` ${instr} ` },
	...(result === undefined
		? []
		: [{ text: '', fieldChar: 'separate' } as TextRun, { text: result, field: { instr } }]),
	{ text: '', fieldChar: 'end' },
];

function layoutRuns(model: Partial<DocumentModel>) {
	const input = adaptDocumentModel({
		blocks: [
			{
				type: 'paragraph',
				id: 'p1',
				runs: [
					...field(checkbox, 'FORMCHECKBOX'),
					...field(dropDown, 'FORMDROPDOWN'),
					...field({ kind: 'text' }, 'FORMTEXT', 'Ada'),
				],
			},
		],
		page,
		warnings: [],
		...model,
	});
	return (input.sections[0]!.blocks[0] as LayoutParagraph).runs.filter(
		(run) => run.text || run.object,
	);
}

describe('legacy form fields in Print Layout', () => {
	it('draws check boxes and drop-downs from their data and shades every form field', () => {
		const [box, entries, result] = layoutRuns({});
		expect(box).toMatchObject({
			text: '',
			background: '#d9d9d9',
			object: { formCheckbox: true, altText: '☒' },
		});
		expect(entries).toMatchObject({ text: 'New', background: '#d9d9d9' });
		expect(result).toMatchObject({ text: 'Ada', background: '#d9d9d9' });
	});

	it.each([14, 15])(
		'adds auto checkbox font metrics only in modern mode (%i)',
		(compatibilityMode) => {
			const [box] = layoutRuns({ compatibilityMode });
			expect(Boolean(box?.object?.autoFormCheckboxUsesBoxFontMetrics)).toBe(
				compatibilityMode === 15,
			);
		},
	);

	it('leaves form fields unshaded when the document turns shading off', () => {
		expect(layoutRuns({ formFieldShading: false }).every((run) => !run.background)).toBe(true);
	});

	it('sizes a check box from its field code, not from its begin marker (R-case-cocher)', () => {
		// Word: a 12 pt begin run (16: the default) before a 10 pt code draws a 10 pt box on a 10 pt
		// line; a 10 pt begin before a 20 pt code a 20 pt box, in modes 11 and 15 alike.
		const box = (beginPt: number, codePt: number) => {
			const input = adaptDocumentModel({
				blocks: [
					{
						type: 'paragraph',
						id: 'p1',
						runs: [
							{
								text: '',
								fieldChar: 'begin',
								formField: { kind: 'checkbox', checkBox: { default: false, sizeAuto: true } },
								fontSize: beginPt,
							},
							{ text: '', fieldCode: ' FORMCHECKBOX ', fontSize: codePt },
							{ text: '', fieldChar: 'separate', fontSize: codePt },
							{ text: '', fieldChar: 'end', fontSize: codePt },
						],
					},
				],
				page,
				warnings: [],
			});
			const run = (input.sections[0]!.blocks[0] as LayoutParagraph).runs.find((r) => r.object);
			return { sizePt: run!.fontSizePt, heightPt: (run!.object!.heightPx * 3) / 4 };
		};
		expect(box(12, 10)).toEqual({ sizePt: 10, heightPt: 10 });
		expect(box(10, 20)).toEqual({ sizePt: 20, heightPt: 20 });
		expect(box(20, 10)).toEqual({ sizePt: 10, heightPt: 10 });
	});
});
