import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { openPdf } from '../../pdf/index';
import { pageReference, relativePageReferenceText } from '../page-reference-field';
import { exportDocxPdf } from './export-pdf';

// PAGEREF \p shows "above" or "below" when it is on its bookmark's page, else "on page N".

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFakeMeasurer();

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const field = (instruction: string, cached: string) =>
	`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>` +
	`<w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(cached)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const pageBreak = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const marked = (id: number, name: string, text: string) =>
	`<w:p><w:bookmarkStart w:id="${id}" w:name="${name}"/>${run(text)}<w:bookmarkEnd w:id="${id}"/></w:p>`;

async function pagesText(body: string): Promise<string[]> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes } = await exportDocxPdf(model, { measurer });
	const pdf = await openPdf(bytes);
	const texts: string[] = [];
	for (let index = 0; index < pdf.pageCount; index++)
		texts.push(
			(await pdf.page(index)).spans
				.map((span) => span.text.trim())
				.filter(Boolean)
				.join(' '),
		);
	return texts;
}

describe('PAGEREF \\p', () => {
	it('reads the switch beside \\h and MERGEFORMAT', () => {
		expect(pageReference('PAGEREF _Ref1 \\p \\h \\* MERGEFORMAT')).toEqual({
			bookmark: '_ref1',
			relative: true,
		});
		expect(pageReference('PAGEREF _Ref1 \\h')).toEqual({ bookmark: '_ref1', relative: false });
		expect(pageReference('PAGEREF _Ref1 \\* roman')).toBeUndefined();
	});

	it('says above or below on the same page, and the page otherwise', async () => {
		const [first, second] = await pagesText(
			marked(1, 'Before', 'Before text') +
				`<w:p>${run('Up ')}${field('PAGEREF Before \\p \\h', 'x')}${run(' Down ')}${field('PAGEREF After \\p', 'x')}${run(' Far ')}${field('PAGEREF Later \\p', 'x')}</w:p>` +
				marked(2, 'After', 'After text') +
				pageBreak +
				marked(3, 'Later', 'Later text') +
				`<w:p>${run('Back ')}${field('PAGEREF Before \\p', 'x')}</w:p>`,
		);
		expect(first).toContain('Up above Down below Far on page 2');
		expect(second).toContain('Back on page 1');
	});

	it('compares positions within one paragraph', () => {
		const at = { page: 0, order: 3, label: '1' };
		expect(relativePageReferenceText({ ...at, offset: 10 }, { ...at, offset: 2 })).toBe('above');
		expect(relativePageReferenceText({ ...at, offset: 2 }, { ...at, offset: 10 })).toBe('below');
	});

	it('finds a bookmark on the later page of a paragraph that spans pages', async () => {
		const words = Array.from({ length: 1200 }, (_, i) => `word${i}`).join(' ');
		const texts = await pagesText(
			`<w:p>${run('Ref ')}${field('PAGEREF Late \\h', 'x')}${run(' Rel ')}${field('PAGEREF Late \\p', 'x')}</w:p>` +
				`<w:p>${run(words)}<w:bookmarkStart w:id="1" w:name="Late"/>${run(' marked')}<w:bookmarkEnd w:id="1"/></w:p>`,
		);
		expect(texts.length).toBeGreaterThan(1);
		const page = texts.findIndex((text) => text.includes('marked')) + 1;
		expect(page).toBeGreaterThan(1);
		expect(texts[0]).toContain(`Ref ${page} Rel on page ${page}`);
	});
});
