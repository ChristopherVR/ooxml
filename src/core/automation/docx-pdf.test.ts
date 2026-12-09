import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { createDocument } from '../docx/model';
import { saveDocx } from '../docx/save';
import { WORD_NS } from '../docx/xml';
import { exportDocxToPdf } from './docx-pdf';
import { findAutomationTool } from './tools/index';

/** A document of three pages, one paragraph each. */
async function threePages() {
	const zip = await JSZip.loadAsync(await saveDocx(createDocument()));
	const page = (text: string, last = false) =>
		`<w:p><w:r><w:t>${text}</w:t></w:r>${last ? '' : '<w:r><w:br w:type="page"/></w:r>'}</w:p>`;
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${page('Item one')}${page('Item two')}${page('Item three', true)}<w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const header = (bytes: Uint8Array) => new TextDecoder().decode(bytes.subarray(0, 5));
/** The page objects of a PDF written without object streams. */
const pageCount = (bytes: Uint8Array) =>
	new TextDecoder('latin1').decode(bytes).match(/\/Type\s*\/Page\b/gu)?.length ?? 0;

describe('saving a document as PDF', () => {
	it('writes every page, or a range of them, with the report', async () => {
		const input = await threePages();
		const all = await exportDocxToPdf(input);
		expect(header(all.bytes)).toBe('%PDF-');
		expect(all.report.pages).toBe(3);
		expect(pageCount(all.bytes)).toBe(3);
		const two = await exportDocxToPdf(input, { pages: { from: 2, to: 3 } });
		expect(two.report.pages).toBe(2);
		expect(pageCount(two.bytes)).toBe(2);
	});

	it('refuses a range with no page', async () => {
		const input = await threePages();
		await expect(exportDocxToPdf(input, { pages: { from: 3, to: 2 } })).rejects.toThrow(
			'selects no page',
		);
		await expect(exportDocxToPdf(input, { pages: { from: 4, to: 9 } })).rejects.toThrow(
			'selects no page',
		);
	});
});

it('exports through the tool definition', async () => {
	const tool = findAutomationTool('docx_export_pdf');
	if (tool?.kind !== 'export') throw new Error('expected an export tool');
	expect(tool.outputExtension).toBe('.pdf');
	const result = await tool.run(await threePages(), { pages: { from: 1, to: 1 } });
	expect(header(result.bytes)).toBe('%PDF-');
	expect(result).toMatchObject({ report: { pages: 1 } });
	await expect(tool.run(await threePages(), { pages: { from: 0, to: 1 } })).rejects.toThrow(
		'Invalid docx_export_pdf parameters',
	);
});
