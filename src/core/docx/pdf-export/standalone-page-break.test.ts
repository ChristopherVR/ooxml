import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { loadDocx } from '../index';
import { packProbe } from '../word-spacing-docs';
import { exportDocxPdf } from './index';

const pageBreak = '<w:r><w:br w:type="page"/></w:r>';
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
const paragraph = (runs: string) =>
	`<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:lineRule="exact" w:line="300"/></w:pPr>${runs}</w:p>`;
const section =
	'<w:sectPr><w:pgSz w:w="7500" w:h="7500"/><w:pgMar w:top="750" w:right="750" w:bottom="750" w:left="750"/></w:sectPr>';

const table =
	`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr>` +
	`<w:trPr><w:trHeight w:hRule="exact" w:val="600"/></w:trPr><w:tc>` +
	paragraph(text('Table row')) +
	`</w:tc></w:tr></w:tbl>`;

async function renderedPages(mode: number, lines: number, ending: string) {
	const filler = Array.from({ length: lines }, (_, index) => paragraph(text(`Line ${index + 1}`)));
	const { model } = await loadDocx(await packProbe(filler.join('') + ending, section, mode, false));
	const { bytes } = await exportDocxPdf(model);
	const pdf = await openPdf(bytes);
	return Promise.all(
		Array.from({ length: pdf.pageCount }, async (_, index) => {
			const { spans } = await pdf.page(index);
			return spans
				.map((span) => span.text)
				.join(' ')
				.replace(/\s+/gu, ' ')
				.trim();
		}),
	);
}

// Match the break paragraph/fit distinction reported for Word modes 12, 14 and 15 on #802.
it.each([12, 14, 15])(
	'moves an overflowing standalone page break to its own PDF page (mode %i)',
	async (mode) => {
		const pages = await renderedPages(mode, 20, paragraph(pageBreak) + paragraph(text('Next')));
		expect(pages).toHaveLength(3);
		expect(pages[0]).toContain('Line 20');
		expect(pages[1]).toBe('');
		expect(pages[2]).toBe('Next');
	},
);

it('uses one page boundary when the marker fits or is followed by text in its paragraph', async () => {
	const fitting = await renderedPages(15, 19, paragraph(pageBreak) + paragraph(text('Next')));
	const leading = await renderedPages(15, 20, paragraph(pageBreak + text('Next')));
	expect(fitting).toEqual([expect.stringContaining('Line 19'), 'Next']);
	expect(leading).toEqual([expect.stringContaining('Line 20'), 'Next']);
});

// Word 16.0.20625 moves the break's line to the next page here as well (modes 12, 14 and 15).
it('ends with a blank page when the last break has no room on the page', async () => {
	const pages = await renderedPages(15, 20, paragraph(pageBreak));
	expect(pages).toEqual([expect.stringContaining('Line 20'), '']);
	const fitting = await renderedPages(15, 19, paragraph(pageBreak));
	expect(fitting).toEqual([expect.stringContaining('Line 19')]);
});

it.each(['', '<w:bookmarkStart w:id="0" w:name="separator"/><w:bookmarkEnd w:id="0"/>'])(
	'moves an overflowing break after a table to its own page, with or without a separator (%s)',
	async (mark) => {
		const after = paragraph(pageBreak) + paragraph(text('Next'));
		const withSeparator = await renderedPages(14, 17, table + paragraph(mark) + after);
		const withoutSeparator = await renderedPages(14, 18, table + after);
		expect(withSeparator).toEqual([expect.stringContaining('Table row'), '', 'Next']);
		expect(withoutSeparator).toEqual([expect.stringContaining('Table row'), '', 'Next']);
	},
);

it('does not treat a multiline blank paragraph after a table as its one-line separator', async () => {
	const multiline = paragraph('<w:r><w:br/></w:r>');
	const after = paragraph(pageBreak) + paragraph(text('Next'));
	const pages = await renderedPages(14, 16, table + multiline + after);
	expect(pages).toEqual([expect.stringContaining('Table row'), '', 'Next']);
});

it('does not collapse a break following authored empty text paragraphs without a table separator', async () => {
	const pages = await renderedPages(
		14,
		18,
		paragraph('') + paragraph('') + paragraph(pageBreak) + paragraph(text('Next')),
	);
	expect(pages).toEqual([expect.stringContaining('Line 18'), '', 'Next']);
});
