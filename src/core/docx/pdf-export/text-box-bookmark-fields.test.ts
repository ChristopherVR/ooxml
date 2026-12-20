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
const textBox = (id: number, bookmark: string, text: string, fields = '') =>
	`<w:r><w:drawing><wp:inline><wp:extent cx="2743200" cy="457200"/><wp:docPr id="${id}" name="Box ${id}"/>` +
	`<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>` +
	`<wps:txbx><w:txbxContent><w:p><w:bookmarkStart w:id="${id}" w:name="${bookmark}"/>${run(text)}<w:bookmarkEnd w:id="${id}"/>${fields}</w:p></w:txbxContent></wps:txbx>` +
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

// Word 16.0.20625. A repeating text box names the body bookmark's page even on page v.
// Its own bookmark stays on iv when the next section inherits the same header or footer.
it.each(['header', 'footer'])('refreshes references in a %s text box', async (kind) => {
	const zip = new JSZip();
	const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
	const tag = kind === 'header' ? 'hdr' : 'ftr';
	const fields =
		field('PAGEREF Target \\p', 'stale') +
		run(' / ') +
		field('PAGEREF Target', 'old') +
		run(' / ') +
		field('PAGEREF Target', 'locked').replace(
			'w:fldCharType="begin"',
			'w:fldCharType="begin" w:fldLock="1"',
		) +
		run(' / ') +
		field('PAGEREF Story', 'stale');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:r="${r}"><w:body>` +
			`<w:p>${run('Box ')}${field('PAGEREF BoxMark \\p', 'wrong')}</w:p>` +
			`<w:p><w:pPr><w:pageBreakBefore/><w:sectPr><w:${kind}Reference w:type="default" r:id="rId1"/><w:pgNumType w:fmt="lowerRoman" w:start="4"/></w:sectPr></w:pPr>` +
			`<w:bookmarkStart w:id="1" w:name="Target"/>${run('Second')}<w:bookmarkEnd w:id="1"/></w:p>` +
			`<w:p>${run('Again ')}${field('PAGEREF BoxMark', 'wrong')}</w:p>` +
			'<w:sectPr><w:pgNumType w:fmt="upperLetter" w:start="2"/></w:sectPr></w:body></w:document>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${r}/${kind}" Target="${kind}1.xml"/></Relationships>`,
	);
	zip.file(
		`word/${kind}1.xml`,
		`<w:${tag} xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wps="${WPS}"><w:bookmarkStart w:id="10" w:name="Story"/><w:p>${textBox(11, 'BoxMark', 'See ', fields)}</w:p><w:bookmarkEnd w:id="10"/></w:${tag}>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const saved = JSON.stringify(model.sections);
	const { bytes } = await exportDocxPdf(model, { measurer, pageReferenceLanguage: 'nl' });
	const pdf = await openPdf(bytes);
	expect(pdf.pageCount).toBe(3);
	for (const index of [0, 1, 2]) {
		const text = (await pdf.page(index)).spans
			.map((span) => span.text)
			.join(' ')
			.replace(/\s+/g, ' ');
		expect(text).toContain(`See op pagina v / v / locked / ${index === 2 ? 'A' : 'i'}`);
		if (index === 0) expect(text).toContain('Box op pagina iv');
		if (index === 2) expect(text).toContain('Again iv');
	}
	expect(JSON.stringify(model.sections)).toBe(saved);
});
