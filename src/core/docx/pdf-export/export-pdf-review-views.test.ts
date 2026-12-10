import { inflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { originalReviewStructure } from '../review-final-structure';
import { exportDocxPdf } from './export-pdf';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFakeMeasurer();
const stamp = 'w:author="Author" w:date="2026-01-01T00:00:00Z"';
const numbering = `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;

async function docx(body: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	zip.file('word/numbering.xml', numbering);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>`,
	);
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}

/** Every painted string, in content order, joined. */
function painted(bytes: Uint8Array): string {
	const raw = Buffer.from(bytes).toString('latin1');
	let text = '';
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		if (
			!/\/Filter \/FlateDecode/.test(match[1]!) ||
			/\/Subtype \/(Image|Form)|\/Length1|\/N 3/.test(match[1]!)
		)
			continue;
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		const content = inflateSync(bytes.subarray(start, start + length)).toString('latin1');
		for (const op of content.matchAll(/\(((?:\\.|[^\\)])*)\) Tj/g)) text += `${op[1]}|`;
	}
	return text;
}
/** The painted lines, top to bottom. */
function lines(bytes: Uint8Array): string[] {
	const raw = Buffer.from(bytes).toString('latin1');
	const found: { x: number; y: number; text: string }[] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		if (
			!/\/Filter \/FlateDecode/.test(match[1]!) ||
			/\/Subtype \/(Image|Form)|\/Length1|\/N 3/.test(match[1]!)
		)
			continue;
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		const content = inflateSync(bytes.subarray(start, start + length)).toString('latin1');
		for (const op of content.matchAll(
			/1 0 0 -1 ([\d.]+) ([\d.]+) Tm[^(]*\(((?:\\.|[^\\)])*)\) Tj/g,
		))
			found.push({ x: Number(op[1]), y: Number(op[2]), text: op[3]! });
	}
	const rows = new Map<number, { x: number; text: string }[]>();
	for (const item of found) {
		const key = Math.round(item.y * 2) / 2;
		rows.set(key, [...(rows.get(key) ?? []), item]);
	}
	return [...rows.entries()]
		.sort(([a], [b]) => a - b)
		.map(([, items]) =>
			items
				.sort((a, b) => a.x - b.x)
				.map((item) => item.text)
				.join('')
				.replace(/\s+/g, ' ')
				.trim(),
		);
}
const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const insertedMark = (id: number, content: string) =>
	`<w:p><w:pPr><w:rPr><w:ins w:id="${id}" ${stamp}/></w:rPr></w:pPr>${content}</w:p>`;
const insertedRun = (id: number, text: string) =>
	`<w:ins w:id="${id}" ${stamp}><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:ins>`;
const cell = (content: string, tcPr = '') => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${content}</w:tc>`;
const table = (rows: string) =>
	`<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows}</w:tbl>${p('After.')}`;

describe('PDF export of the Original view', () => {
	it('joins a paragraph whose mark was inserted and drops inserted text and rows', async () => {
		const model = await docx(
			p('First.') +
				insertedMark(
					1,
					`<w:r><w:t xml:space="preserve">Joined, </w:t></w:r>${insertedRun(2, 'new ')}`,
				) +
				p('so one line.') +
				table(
					`<w:tr>${cell(p('Row1A'))}${cell(p('Row1B'))}</w:tr>` +
						`<w:tr><w:trPr><w:ins w:id="3" ${stamp}/></w:trPr>${cell(insertedMark(4, insertedRun(5, 'NewA')))}${cell(insertedMark(6, ''))}</w:tr>`,
				),
		);
		const original = originalReviewStructure(model);
		expect(original.blocks).toHaveLength(4);
		expect(model.blocks).toHaveLength(5);
		const clean = await docx(
			p('First.') +
				p('Joined, so one line.') +
				table(`<w:tr>${cell(p('Row1A'))}${cell(p('Row1B'))}</w:tr>`),
		);
		const exported = lines((await exportDocxPdf(model, { measurer, markup: 'original' })).bytes);
		expect(exported).toEqual(lines((await exportDocxPdf(clean, { measurer })).bytes));
		expect(exported).toContain('Joined, so one line.');
		// No Markup keeps them all.
		const final = lines((await exportDocxPdf(model, { measurer })).bytes).join('|');
		expect(final).toContain('NewA');
		expect(final).toContain('new');
	});
});

describe('PDF markup balloons for list-number and cell changes', () => {
	it('shows Word’s "Formatted Bullets and Numbering" and "Inserted Cells" balloons', async () => {
		const model = await docx(
			`<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/><w:numberingChange w:id="1" ${stamp} w:original="%1:1:0:."/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>` +
				table(
					`<w:tr>${cell(p('Kept'))}${cell(p('Added'), `<w:cellIns w:id="2" ${stamp}/>`)}</w:tr>`,
				),
		);
		const text = painted((await exportDocxPdf(model, { measurer, markup: 'all' })).bytes);
		expect(text.replaceAll('|', '')).toContain('Formatted Bullets and Numbering');
		expect(text.replaceAll('|', '')).toContain('Inserted Cells');
		// Without markup there are no balloons.
		const plain = painted((await exportDocxPdf(model, { measurer })).bytes).replaceAll('|', '');
		expect(plain).not.toContain('Inserted Cells');
	});
});
