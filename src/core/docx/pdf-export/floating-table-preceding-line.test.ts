import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { loadDocx } from '../index';
import { pageLines } from '../pdf-import/lines';
import { exportDocxPdf } from './index';

const namespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const exact = (line: number, after = 0) =>
	`<w:spacing w:before="0" w:after="${after}" w:line="${line}" w:lineRule="exact"/>`;
const run = (text: string) => `<w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t>${text}</w:t></w:r>`;
const section =
	'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

it.each([
	[14, 'text', -44, 2, 1],
	[15, 'text', -44, 2, 1],
	[14, 'margin', 11956, 2, 1],
	[15, 'margin', 11956, 2, 1],
	[14, 'text', 46, 1, 1],
	[15, 'text', 46, 1, 1],
	[14, 'text', -44, 2, 40],
	[15, 'text', -44, 2, 40],
	[14, 'margin', 12556, 2, 40],
	[15, 'margin', 12556, 2, 40],
] as const)(
	'preserves a readable preceding line in mode %i with %s anchor at %i',
	async (mode, anchor, offset, pages, prefixLines) => {
		const prefix = Array.from({ length: prefixLines }, (_, i) => {
			const last = i + 1 === prefixLines;
			return `<w:p><w:pPr>${exact(prefixLines === 1 ? 12000 : 315)}</w:pPr>${run(last ? 'PRECEDE' : 'Line ' + (i + 1))}</w:p>`;
		}).join('');
		const tablePosition = `<w:tblpPr w:vertAnchor="${anchor}" w:horzAnchor="margin" w:tblpY="${offset}"/>`;
		const table = `<w:tbl><w:tblPr>${tablePosition}<w:tblW w:w="9360" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${run('TABLE REF')}</w:p></w:tc></w:tr></w:tbl>`;
		const mark = `<w:p><w:pPr>${exact(24, 240)}<w:jc w:val="center"/></w:pPr></w:p>`;
		const follower = `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${run('FOLLOW REF')}</w:p>`;
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${namespace}"><w:body>${prefix}${table}${mark}${follower}${section}</w:body></w:document>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		model.compatibilityMode = mode;
		const { bytes, report } = await exportDocxPdf(model, { now: new Date('2026-01-01T00:00:00Z') });
		const pdf = await openPdf(bytes);
		expect(report.pages).toBe(pages);
		expect(pdf.pageCount).toBe(pages);
		const visibleLines = async (index: number) => {
			const page = await pdf.page(index);
			return pageLines(page.index, page.spans).lines.map(({ text }) => text.trim());
		};
		const first = await visibleLines(0);
		expect(first).toContain('PRECEDE');
		if (pages > 1) expect(first).not.toContain('TABLE REF');
		expect(await visibleLines(pages - 1)).toEqual(
			expect.arrayContaining(['TABLE REF', 'FOLLOW REF']),
		);
	},
);

it.each([
	['legacy-near-foot', 1],
	['legacy-closer-to-foot', 1],
	['legacy-fits', 0],
	['modern-same-margin', 0],
	['legacy-text-between', 1],
] as const)('places the second floating table in %s', async (fixture, secondPage) => {
	const { model } = await loadDocx(
		await readFile(new URL('./__fixtures__/adjacent-floats/' + fixture + '.docx', import.meta.url)),
	);
	const data = await readFile(
		new URL('./__fixtures__/fonts/LiberationSans-Regular.subset.ttf', import.meta.url),
	);
	const { bytes } = await exportDocxPdf(model, { fonts: [{ family: 'Arial', data }] });
	const pdf = await openPdf(bytes);
	const visible = async (index: number) => {
		const page = await pdf.page(index);
		return pageLines(page.index, page.spans).lines.map(({ text }) => text.trim());
	};
	const first = await visible(0);
	expect(first).toContain('TABLE0 REF');
	expect(first).toContain('Prefix 40');
	if (fixture === 'legacy-text-between') expect(first).toContain('FOLLOW0');
	expect(await visible(secondPage)).toContain('TABLE1 REF');
	if (secondPage) expect(first).not.toContain('TABLE1 REF');
});

it.each([
	['legacy-empty-mark', 1],
	['legacy-visible-mark', 1],
	['legacy-mark-goes-to-next-page', 1],
	['modern-mode', 0],
	['legacy-reverse-offsets', 1],
] as const)('keeps trailing spacing between two floats in %s', async (fixture, followerPage) => {
	const { model } = await loadDocx(
		await readFile(
			new URL('./__fixtures__/adjacent-float-spacing/' + fixture + '.docx', import.meta.url),
		),
	);
	const data = await readFile(
		new URL('./__fixtures__/fonts/LiberationSans-Regular.subset.ttf', import.meta.url),
	);
	const { bytes } = await exportDocxPdf(model, { fonts: [{ family: 'Arial', data }] });
	const pdf = await openPdf(bytes);
	expect(pdf.pageCount).toBe(followerPage + 1);
	const page1 = await pdf.page(0);
	const first = pageLines(page1.index, page1.spans).lines.map(({ text }) => text.trim());
	expect(first).toContain('TABLE0 REF');
	expect(first).toContain('TABLE1 REF');
	if (fixture === 'legacy-visible-mark') {
		const mark = page1.spans.find(({ text }) => text.startsWith('MARK'));
		const secondTable = page1.spans.find(({ text }) => text.startsWith('TABLE1'));
		expect(mark).toBeDefined();
		expect(secondTable).toBeDefined();
		expect(mark!.y).toBeGreaterThan(secondTable!.y);
	}
	const follower = await pdf.page(followerPage);
	expect(pageLines(follower.index, follower.spans).lines.map(({ text }) => text.trim())).toContain(
		'FOLLOW1',
	);
	if (followerPage) expect(first).not.toContain('FOLLOW1');
});
