import { includedBlocks } from '../../../docx/include-fields';
import type { Block, TextRun } from '../../../docx/model';
import type { SecurityCase } from '../case';

const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const field = (code: string, nested: TextRun[], result: string): TextRun[] => [
	{ text: '', fieldChar: 'begin' },
	{ text: '', fieldCode: code },
	...nested,
	{ text: '', fieldChar: 'separate' },
	{ text: result },
	{ text: '', fieldChar: 'end' },
];
const included = (runs: TextRun[]) => {
	const blocks: Block[] = [{ type: 'paragraph', id: 'p', runs }];
	return includedBlocks({ blocks }, {}, 'x-');
};

export const cases: readonly SecurityCase[] = [
	{
		// Only paragraphs and runs were counted, so a file with one run of any length passed every
		// limit, and was copied for each of the thousands of fields that named it.
		name: 'an included run counts by its length',
		limits: { ms: 2000, heapMb: 64 },
		run() {
			const refused = (run: TextRun) => {
				try {
					included([run]);
					return false;
				} catch (error) {
					return error instanceof RangeError;
				}
			};
			const long = 'x'.repeat(60_000_000);
			return [
				refused({ text: long }),
				refused({ text: '', equation: { omml: long, display: false } }),
				refused({ text: 'x' }),
			];
		},
		expected: [true, true, false],
	},
	{
		// INCLUDETEXT copied an equation of the other file as it was, so a field instruction or an
		// object in its markup came to act in the host document.
		name: 'an included equation brings no field',
		limits: { ms: 1000, heapMb: 64 },
		run() {
			const omml = `<m:oMath xmlns:m="${M}" xmlns:w="${W}"><m:r><w:instrText>INCLUDETEXT "//host/x"</w:instrText></m:r></m:oMath>`;
			const { blocks, lost } = included([{ text: '', equation: { omml, display: false } }]);
			return { copied: JSON.stringify(blocks).includes('INCLUDETEXT'), lost };
		},
		expected: { copied: false, lost: ['objects'] },
	},
	{
		// The result of a field nested in another field's instruction, which Word never shows, came
		// in as text of the document.
		name: 'an included field does not show what its instruction compares',
		limits: { ms: 1000, heapMb: 64 },
		run() {
			const secret = field('MERGEFIELD Secret', [], 'secret');
			const { blocks } = included(field('IF ', secret, 'shown'));
			const text = JSON.stringify(blocks);
			return { shown: text.includes('shown'), secret: text.includes('secret') };
		},
		expected: { shown: true, secret: false },
	},
];
