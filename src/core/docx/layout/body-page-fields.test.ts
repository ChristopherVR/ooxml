import { describe, expect, it } from 'vitest';
import { createDocument, type DocumentModel, type Paragraph, type TextRun } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';
import type { LayoutBlockBox } from './result';
import { pageFieldResult } from '../page-field-result';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 5, lineHeightOf: () => 20 };

const field = (instr: string, cached: string, flags?: TextRun['fieldFlags']): TextRun[] => [
	{ text: '', fieldChar: 'begin', ...(flags && { fieldFlags: flags }) },
	{ text: '', fieldCode: ` ${instr} ` },
	{ text: '', fieldChar: 'separate' },
	{ text: cached, field: { instr }, ...(flags && { fieldFlags: flags }) },
	{ text: '', fieldChar: 'end' },
];

function model(...paragraphs: Paragraph[]): DocumentModel {
	const document = createDocument();
	document.blocks = paragraphs;
	return document;
}

/** The text each page draws, block by block. */
function pageTexts(document: DocumentModel): string[] {
	const text = (block: LayoutBlockBox): string =>
		block.kind === 'table'
			? block.rows.flatMap((row) => row.cells.flatMap((cell) => cell.map(text))).join('')
			: block.lines.flatMap((line) => line.fragments.map((fragment) => fragment.text)).join('');
	return layoutDocumentModel(document, measurer).pages.map((page) =>
		page.columns.flatMap((column) => column.blocks.map(text)).join('|'),
	);
}

describe('PAGE, NUMPAGES and SECTIONPAGES in the body', () => {
	it('draw where pagination puts them, as Word repaginates them', () => {
		const document = model(
			{ type: 'paragraph', id: 'a', runs: [{ text: 'Page ' }, ...field('PAGE', '9')] },
			{ type: 'paragraph', id: 'b', runs: [{ text: '', break: 'page' }] },
			{
				type: 'paragraph',
				id: 'c',
				runs: [
					{ text: 'Page ' },
					...field('PAGE', '9'),
					{ text: ' of ' },
					...field('NUMPAGES', '9'),
					{ text: ' in ' },
					...field('SECTIONPAGES', '9'),
				],
			},
		);
		const pages = pageTexts(document);
		expect(pages[0]).toContain('Page 1');
		expect(pages[1]).toContain('Page 2 of 2 in 2');
	});

	it('apply the number format switches and keep a locked result', () => {
		const document = model(
			{ type: 'paragraph', id: 'a', runs: [{ text: '', break: 'page' }] },
			{
				type: 'paragraph',
				id: 'b',
				runs: [
					...field('PAGE \\* roman', 'x'),
					{ text: ' ' },
					...field('PAGE \\* ArabicDash', 'x'),
					{ text: ' ' },
					...field('PAGE', 'kept', { locked: true }),
				],
			},
		);
		expect(pageTexts(document)[1]).toContain('ii - 2 - kept');
	});
});

describe('pageFieldResult', () => {
	const values = { page: 'iv', pageNumber: 4, numPages: '12', sectionPages: '3' };
	it('gives the section label unless a number format asks for another', () => {
		expect(pageFieldResult('PAGE', values)).toBe('iv');
		expect(pageFieldResult('PAGE \\* MERGEFORMAT', values)).toBe('iv');
		expect(pageFieldResult('PAGE \\* Arabic', values)).toBe('4');
		expect(pageFieldResult('PAGE \\* ALPHABETIC', values)).toBe('D');
		expect(pageFieldResult('NUMPAGES \\* roman', values)).toBe('xii');
		expect(pageFieldResult('SECTIONPAGES \\* CardText', values)).toBe('three');
		expect(pageFieldResult('NUMPAGES \\* CardText \\* Upper', values)).toBe('TWELVE');
		expect(pageFieldResult('DATE', values)).toBeUndefined();
	});
});
