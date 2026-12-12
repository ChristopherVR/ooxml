/**
 * Table cell properties a dirty save rebuilds from the model: merge state (`gridSpan`, `rowSpan`,
 * `hMerge`, `vMerge`), text direction, anchoring and overflow (`vert`, `anchor`, `anchorCtr`,
 * `horzOverflow`) and the two diagonal borders (`a:lnTlToBr`, `a:lnBlToTr`). Each must come back
 * as authored when the slide is rewritten without any edit to the table, and again on a clean
 * save of that result.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../index';

const fixture = fileURLToPath(new URL('../fixtures/table-paragraph-layout.pptx', import.meta.url));
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const line = (name: string, color: string) =>
	`<a:${name} w="12700"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:${name}>`;
const cell = (text: string, attributes = '', tcPr = '<a:tcPr/>') =>
	`<a:tc${attributes}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></a:txBody>${tcPr}</a:tc>`;
const TABLE =
	`<a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="2286000"/><a:gridCol w="2286000"/></a:tblGrid>` +
	`<a:tr h="370840">${cell('Spans two columns', ' gridSpan="2"', `<a:tcPr vert="vert270" anchor="ctr" anchorCtr="1" horzOverflow="overflow">${line('lnTlToBr', 'FF0000')}${line('lnBlToTr', '0000FF')}</a:tcPr>`)}${cell('', ' hMerge="1"')}</a:tr>` +
	`<a:tr h="370840">${cell('Spans two rows', ' rowSpan="2"', '<a:tcPr anchor="b"/>')}${cell('B2')}</a:tr>` +
	`<a:tr h="370840">${cell('', ' vMerge="1"')}${cell('B3', '', '<a:tcPr vert="eaVert" anchor="t"/>')}</a:tr></a:tbl>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table 1"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="4572000" cy="1112520"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">${TABLE}</a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function deck(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', SLIDE);
	return zip.generateAsync({ type: 'uint8array' });
}

async function dirtySave(bytes: Uint8Array): Promise<Uint8Array> {
	const handler = new PptxHandler();
	const data = await handler.load(buffer(bytes));
	for (const slide of data.slides) slide.isDirty = true;
	return handler.save(data.slides);
}

/** The cells of the saved table, row by row: each `a:tc` start tag and its `a:tcPr`. */
async function cells(bytes: Uint8Array): Promise<string[][]> {
	const xml = await (await JSZip.loadAsync(bytes)).file('ppt/slides/slide1.xml')!.async('string');
	return [...xml.matchAll(/<a:tr\b[^>]*>([\s\S]*?)<\/a:tr>/g)].map(([, row]) =>
		[...row!.matchAll(/<a:tc\b([^>]*)>[\s\S]*?(<a:tcPr\b[\s\S]*?(?:\/>|<\/a:tcPr>))<\/a:tc>/g)].map(
			([, attributes, tcPr]) => `${attributes!.trim()} ${tcPr}`,
		),
	);
}

describe('table cell properties through a dirty save', () => {
	it('keeps merge state, text direction, anchoring, overflow and diagonal borders', async () => {
		const saved = await cells(await dirtySave(await deck()));
		const [first, second, third] = saved;
		expect(first?.[0]).toMatch(/^gridSpan="2" /);
		expect(first?.[0]).toMatch(/<a:tcPr\b[^>]*\bvert="vert270"/);
		expect(first?.[0]).toMatch(/<a:tcPr\b[^>]*\banchor="ctr"/);
		expect(first?.[0]).toMatch(/<a:tcPr\b[^>]*\banchorCtr="1"/);
		expect(first?.[0]).toMatch(/<a:tcPr\b[^>]*\bhorzOverflow="overflow"/);
		expect(first?.[0]).toMatch(/<a:lnTlToBr\b[^>]*>[\s\S]*?val="FF0000"[\s\S]*?<\/a:lnTlToBr>/);
		expect(first?.[0]).toMatch(/<a:lnBlToTr\b[^>]*>[\s\S]*?val="0000FF"[\s\S]*?<\/a:lnBlToTr>/);
		expect(first?.[1]).toMatch(/^hMerge="1" /);
		expect(second?.[0]).toMatch(/^rowSpan="2" /);
		expect(second?.[0]).toMatch(/<a:tcPr\b[^>]*\banchor="b"/);
		expect(third?.[0]).toMatch(/^vMerge="1" /);
		expect(third?.[1]).toMatch(/<a:tcPr\b[^>]*\bvert="eaVert"/);
		expect(third?.[1]).toMatch(/<a:tcPr\b[^>]*\banchor="t"/);
	});

	it('writes the same cells again from the saved deck', async () => {
		const once = await dirtySave(await deck());
		expect(await cells(await dirtySave(once))).toEqual(await cells(once));
	});
});
