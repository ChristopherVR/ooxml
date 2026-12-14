import { inflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { exportDocxPdf } from './export-pdf';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** The decoded page content streams of a PDF. */
function content(bytes: Uint8Array): string {
	const raw = Buffer.from(bytes).toString('latin1');
	const streams: string[] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		if (
			/\/Filter \/FlateDecode/.test(match[1]!) &&
			!/\/Subtype \/(Image|Form)|\/Length1|\/N 3/.test(match[1]!)
		)
			streams.push(inflateSync(bytes.subarray(start, start + length)).toString('latin1'));
	}
	return streams.join('\n');
}

/** The horizontal scale of each lone space the page writes, in order. */
async function spaceScales(paragraph: string, label: string, labelFont: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${paragraph}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rN" Type="${R}/numbering" Target="numbering.xml"/></Relationships>`,
	);
	zip.file(
		'word/numbering.xml',
		`<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${label}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:rPr><w:rFonts w:ascii="${labelFont}" w:hAnsi="${labelFont}" w:cs="${labelFont}"/></w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes } = await exportDocxPdf(model, {});
	return [...content(bytes).matchAll(/([\d.]+) Tz \( \) Tj/g)].map((match) =>
		Math.round(Number(match[1])),
	);
}

const text =
	'<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr><w:t>Item</w:t></w:r>';

describe('the tab after a list label', () => {
	it('is written as an Arial space whatever face draws the label', async () => {
		// Word's PDFs of the public corpus write it so after Calibri, Symbol, Wingdings and Courier
		// New labels: 051f0143's "●" (Noto Sans Symbols, drawn in Calibri) is followed by a 3.07 pt
		// space at 11 pt, Arial's 0.278 em; Calibri's own is 0.226 em.
		const scales = await spaceScales(
			`<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${text}</w:p>`,
			'●',
			'Calibri',
		);
		// The label's tab, then the paragraph mark's space in Calibri.
		expect(scales).toEqual([100, 82]);
	});

	it('keeps the run face for a tab the text types', async () => {
		const scales = await spaceScales(
			`<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr><w:t>A</w:t><w:tab/><w:t>B</w:t></w:r></w:p>`,
			'●',
			'Calibri',
		);
		expect(scales[0]).toBe(82);
	});
});
