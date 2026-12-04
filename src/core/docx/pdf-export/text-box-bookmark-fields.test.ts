import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { openPdf } from '../../pdf/index';
import { exportDocxPdf } from './export-pdf';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const measurer = createFakeMeasurer();

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const field = (instruction: string, cached: string) =>
	`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>` +
	`<w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(cached)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
/** An inline text box whose one paragraph carries `bookmark`. */
const textBox = (id: number, bookmark: string, text: string) =>
	`<w:r><w:drawing><wp:inline><wp:extent cx="2743200" cy="457200"/><wp:docPr id="${id}" name="Box ${id}"/>` +
	`<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>` +
	`<wps:txbx><w:txbxContent><w:p><w:bookmarkStart w:id="${id}" w:name="${bookmark}"/>${run(text)}<w:bookmarkEnd w:id="${id}"/></w:p></w:txbxContent></wps:txbx>` +
	`<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

async function exportedText(body: string): Promise<string[]> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wps="${WPS}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes } = await exportDocxPdf(model, { measurer });
	const pdf = await openPdf(bytes);
	const page = await pdf.page(0);
	return page.spans.map((span) => span.text.trim()).filter(Boolean);
}

describe('cross-references to bookmarks inside text boxes', () => {
	it('shows the page of the paragraph anchoring the box for PAGEREF', async () => {
		const text = await exportedText(
			`<w:p>${run('Box page ')}${field('PAGEREF BoxMark \\h', '9')}</w:p>` +
				'<w:p><w:r><w:br w:type="page"/></w:r></w:p>' +
				`<w:p>${textBox(11, 'BoxMark', 'Heading inside a box')}</w:p>`,
		);
		expect(text.join(' ')).toBe('Box page 2');
	});

	it('keeps the saved result of a REF instead of the missing-reference error', async () => {
		const text = await exportedText(
			`<w:p>${run('Box text ')}${field('REF BoxMark \\h', 'Saved words')}</w:p>` +
				`<w:p>${textBox(12, 'BoxMark', 'Words inside a box')}</w:p>`,
		);
		expect(text.join(' ')).toContain('Box text Saved words');
		expect(text.join(' ')).not.toContain('Error!');
	});

	it('still reports a bookmark that exists nowhere', async () => {
		const text = await exportedText(
			`<w:p>${run('Missing ')}${field('PAGEREF Nowhere \\h', '9')}</w:p>` +
				`<w:p>${textBox(13, 'BoxMark', 'Words inside a box')}</w:p>`,
		);
		expect(text.join(' ')).toContain('Error! Bookmark not defined.');
	});
});
