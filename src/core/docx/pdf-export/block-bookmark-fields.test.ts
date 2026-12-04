import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { openPdf } from '../../pdf/index';
import { exportDocxPdf } from './export-pdf';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFakeMeasurer();

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const field = (instruction: string, cached: string) =>
	`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>` +
	`<w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(cached)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const pageBreak = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
/** A bookmark around `content` whose start and end sit between blocks, not in a paragraph. */
const between = (id: number, name: string, content: string) =>
	`<w:bookmarkStart w:id="${id}" w:name="${name}"/>${content}<w:bookmarkEnd w:id="${id}"/>`;

async function exported(body: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes, report } = await exportDocxPdf(model, { measurer });
	const pdf = await openPdf(bytes);
	const page = await pdf.page(0);
	return {
		text: page.spans
			.map((span) => span.text.trim())
			.filter(Boolean)
			.join(' '),
		raw: Buffer.from(bytes).toString('latin1'),
		notes: report.notes,
	};
}

describe('cross-references to bookmarks that start between blocks', () => {
	it('shows the page of the paragraph the bookmark opens for PAGEREF', async () => {
		const { text } = await exported(
			`<w:p>${run('Part one ')}${field('PAGEREF _Toc1 \\h', '9')}</w:p>` +
				pageBreak +
				between(1, '_Toc1', `<w:p>${run('Part one')}</w:p>`),
		);
		expect(text).toContain('Part one 2');
		expect(text).not.toContain('Error!');
	});

	it('keeps the saved result of a REF instead of the missing-reference error', async () => {
		const { text } = await exported(
			`<w:p>${run('See ')}${field('REF Target \\h', 'Saved words')}</w:p>` +
				between(2, 'Target', `<w:p>${run('Target words')}</w:p>`),
		);
		expect(text).toContain('See Saved words');
		expect(text).not.toContain('Error!');
	});

	it('finds bookmarks between the paragraphs of a table cell and of a content control', async () => {
		const { text } = await exported(
			`<w:p>${run('Cell ')}${field('PAGEREF InCell \\h', '9')}${run(' Control ')}${field('PAGEREF InControl \\h', '9')}</w:p>` +
				pageBreak +
				`<w:tbl><w:tr><w:tc><w:p>${run('first')}</w:p>${between(3, 'InCell', `<w:p>${run('second')}</w:p>`)}</w:tc></w:tr></w:tbl>` +
				pageBreak +
				`<w:sdt><w:sdtPr/><w:sdtContent>${between(4, 'InControl', `<w:p>${run('controlled')}</w:p>`)}</w:sdtContent></w:sdt>`,
		);
		expect(text).toContain('Cell 2 Control 3');
	});

	it('links an internal hyperlink to the bookmark', async () => {
		const { raw, notes } = await exported(
			`<w:p><w:hyperlink w:anchor="_Toc1">${run('Go to part one')}</w:hyperlink></w:p>` +
				pageBreak +
				between(1, '_Toc1', `<w:p>${run('Part one')}</w:p>`),
		);
		expect(raw).toMatch(/\/Subtype \/Link [^\n]*?\/Dest \[\d+ 0 R \/XYZ/);
		expect(notes.join(' ')).not.toContain('Links to bookmarks on no page');
	});

	it('still reports a bookmark that exists nowhere', async () => {
		const { text } = await exported(
			`<w:p>${run('Missing ')}${field('PAGEREF Nowhere \\h', '9')}</w:p>` +
				between(1, '_Toc1', `<w:p>${run('Part one')}</w:p>`),
		);
		expect(text).toContain('Error! Bookmark not defined.');
	});
});
