import { describe, expect, it } from 'vitest';
import { includedBlocks, includeField, MAX_INCLUDED_RUNS } from './include-fields';
import { createDocument, type DocumentModel, type Paragraph, type TextRun } from './index';

describe('includeField', () => {
	it.each([
		[
			'INCLUDETEXT "C:\\\\docs\\\\Price list.docx"',
			{ kind: 'text', file: 'C:\\docs\\Price list.docx' },
		],
		[
			' includetext prices.docx Total \\! \\* MERGEFORMAT ',
			{ kind: 'text', file: 'prices.docx', bookmark: 'Total', keepFormat: true },
		],
		['INCLUDETEXT notes.txt \\c Plain', { kind: 'text', file: 'notes.txt' }],
		['INCLUDEPICTURE "logo.png" \\d', { kind: 'picture', file: 'logo.png' }],
		['IMPORT logo.png \\* MERGEFORMAT', { kind: 'picture', file: 'logo.png', keepFormat: true }],
	])('reads %s', (instr, expected) => expect(includeField(instr)).toEqual(expected));

	it.each([
		['another field', 'LINK Excel.Sheet.12 "a.xlsx"'],
		['DDE', 'DDE excel book.xls'],
		['a name of the object prototype', 'constructor a.docx'],
		['no file', 'INCLUDETEXT'],
		['an empty file', 'INCLUDETEXT ""'],
		['an XML transform', 'INCLUDETEXT a.xml \\t style.xsl'],
		['an XPath', 'INCLUDETEXT a.xml \\x //p'],
		['too many arguments', 'INCLUDEPICTURE a.png b.png'],
		['a switch without its argument', 'INCLUDEPICTURE a.png \\*'],
		['a very long name', `INCLUDETEXT "${'x'.repeat(5000)}"`],
	])('does not read %s', (_what, instr) => expect(includeField(instr)).toBeUndefined());
});

const paragraph = (id: string, runs: TextRun[], more: Partial<Paragraph> = {}): Paragraph => ({
	type: 'paragraph',
	id,
	runs,
	...more,
});
const source = (...blocks: DocumentModel['blocks']): DocumentModel => ({
	...createDocument(),
	blocks,
});
const revision = (kind: 'insert' | 'delete') => ({ kind, author: 'A', date: '', id: '1' }) as const;

describe('includedBlocks', () => {
	it('keeps text, direct formatting and tables under new ids', () => {
		const cell = paragraph('c', [{ text: 'cell', bold: true }]);
		const model = source(paragraph('p', [{ text: 'one', italic: true }], { align: 'center' }), {
			type: 'table',
			id: 't',
			rows: [[{ paragraphs: [cell], sourceBlocks: [cell] }]],
		});
		const { blocks, lost } = includedBlocks(model, {}, 'x-');
		expect(lost).toEqual([]);
		expect(blocks).toMatchObject([
			{ align: 'center', runs: [{ text: 'one', italic: true }] },
			{ rows: [[{ paragraphs: [{ runs: [{ text: 'cell', bold: true }] }] }]] },
		]);
		const ids = JSON.stringify(blocks).match(/"id":"[^"]*"/gu)!;
		expect(ids.every((id) => id.startsWith('"id":"x-'))).toBe(true);
		expect(model.blocks[0]!.id).toBe('p');
	});

	it('leaves out what names a part of the other file, and says so', () => {
		const model = source(
			paragraph(
				'p',
				[
					{ text: 'a', commentIds: ['1'], style: 'Mine' },
					{ text: '', noteReference: { kind: 'footnote', id: '2' } },
					{
						text: '',
						image: {
							relId: 'r1',
							partName: 'word/media/a.png',
							contentType: 'image/png',
							widthPx: 1,
							heightPx: 1,
						},
					},
					{ text: 'web', link: { href: 'https://example.com/' } },
					{ text: 'local', link: { href: 'file:///c:/x' } },
				],
				{ numbering: { numId: 3, level: 0 }, bookmarks: ['Total'], style: 'Heading1' },
			),
		);
		const { blocks, lost } = includedBlocks(
			model,
			{ paragraphStyles: { styles: { Heading1: {} } } as never },
			'x-',
		);
		expect(blocks).toEqual([
			{
				type: 'paragraph',
				id: 'x-0',
				style: 'Heading1',
				runs: [
					{ text: 'a' },
					{ text: 'web', link: { href: 'https://example.com/' } },
					{ text: 'local' },
				],
			},
		]);
		expect([...lost].sort()).toEqual(['links', 'lists', 'notes', 'objects', 'styles']);
	});

	it('takes fields as the text they show, so none acts in this document', () => {
		const model = source(
			paragraph('p', [
				{ text: '', fieldChar: 'begin' },
				{ text: '', fieldCode: 'DDEAUTO cmd "/c calc"' },
				{ text: '', fieldChar: 'separate' },
				{ text: 'shown', field: { instr: 'DDEAUTO cmd "/c calc"' } },
				{ text: '', fieldChar: 'end' },
			]),
		);
		expect(includedBlocks(model, {}, 'x-').blocks).toMatchObject([{ runs: [{ text: 'shown' }] }]);
		expect(JSON.stringify(includedBlocks(model, {}, 'x-'))).not.toContain('DDEAUTO');
	});

	it('takes tracked changes as accepted', () => {
		const model = source(
			paragraph('p', [
				{ text: 'old', revision: revision('delete') },
				{ text: 'new', revision: revision('insert') },
			]),
			paragraph('q', [{ text: 'gone', revision: revision('delete') }], {
				markRevision: revision('delete'),
			}),
		);
		expect(includedBlocks(model, {}, 'x-').blocks).toEqual([
			{ type: 'paragraph', id: 'x-0', runs: [{ text: 'new' }] },
		]);
	});

	it('refuses a document with too much content', () => {
		const runs = Array.from({ length: MAX_INCLUDED_RUNS }, () => ({ text: 'x' }));
		expect(() => includedBlocks(source(paragraph('p', runs)), {}, 'x-')).toThrow(RangeError);
	});
});
