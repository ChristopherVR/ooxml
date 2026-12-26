// The text a reader takes from the PDF of a document with right-to-left runs.
import { inflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { WORD_NS } from '../xml';
import { exportDocxPdf } from './export-pdf';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const override = (content: string) => `<w:bdo w:val="rtl">${content}</w:bdo>`;

/** The page's operators; its streams hold nothing else without fonts and pictures. */
async function content(body: string): Promise<string> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}" xmlns:r="${R}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rL" Type="${R}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes } = await exportDocxPdf(model, { measurer: createFakeMeasurer() });
	const raw = Buffer.from(bytes).toString('latin1');
	const streams: string[] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const data = Buffer.from(bytes).subarray(start, raw.indexOf('\nendstream', start));
		if (!match[1]!.includes('/FlateDecode')) streams.push(data.toString('latin1'));
		else streams.push(inflateSync(data).toString('latin1'));
	}
	return streams.find((stream) => / Tj/.test(stream)) ?? '';
}

/** What a reader that knows `ActualText` takes from the page, in the order of its content. */
function extract(operators: string): string {
	const spans = operators.replace(
		/\/Span <<\/ActualText \(([^)]*)\)>> BDC\n[^]*?\nEMC/g,
		(_, text) => `(${text}) Tj`,
	);
	return [...spans.matchAll(/\(([^)]*)\) Tj/g)].map((match) => match[1]).join('');
}

describe('right-to-left text in the PDF', () => {
	it('reads an overridden Latin run as it is written', async () => {
		const page = await content(
			`<w:p>${run('go ')}${override(run('abc def 12'))}${run(' end')}</w:p>`,
		);
		// Drawn from its last letter to its first, as Word shows it.
		expect(page).toMatch(/\(21 \) Tj[^]*\(fed \) Tj[^]*\(cba \) Tj/);
		expect(extract(page).trim()).toBe('go abc def 12 end');
		expect(page.match(/ActualText/g)).toHaveLength(1);
	});

	it('keeps the text of a link in the element of the link', async () => {
		const page = await content(
			`<w:p>${override(`${run('abc ')}<w:hyperlink r:id="rL">${run('def')}</w:hyperlink>`)}</w:p>`,
		);
		expect(page.match(/ActualText/g)).toHaveLength(2);
		// Every sequence is closed in the one that it was opened in.
		let depth = 0;
		const opened: string[] = [];
		for (const operator of page.split('\n')) {
			if (/B[DM]C$/.test(operator)) {
				depth++;
				if (operator.includes('ActualText')) opened.push(`${depth}`);
			} else if (operator === 'EMC') depth--;
			expect(depth).toBeGreaterThanOrEqual(0);
		}
		expect(depth).toBe(0);
		expect(opened).toEqual(['2', '2']);
	});

	it('writes no ActualText for Hebrew, whose letters readers reverse themselves', async () => {
		const hebrew = '\u05d0\u05d1\u05d2 \u05d3\u05d4\u05d5';
		const page = await content(
			`<w:p><w:pPr><w:bidi/></w:pPr>${run(hebrew)}${override(run(hebrew))}</w:p>`,
		);
		expect(page).not.toContain('ActualText');
	});

	it('writes no ActualText for left-to-right text', async () => {
		expect(await content(`<w:p>${run('one two, 3.')}</w:p>`)).not.toContain('ActualText');
	});
});
