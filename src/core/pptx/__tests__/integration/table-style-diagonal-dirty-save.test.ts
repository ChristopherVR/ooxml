/**
 * A table style's diagonal borders (`a:tcStyle/a:tcBdr/a:tl2br` and `a:tr2bl`) must survive a dirty
 * save of a slide whose table uses that style, and a second dirty save of that result. They sit in
 * `ppt/tableStyles.xml`, not in a cell, so this checks the style part rather than the slide.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../index';

const fixture = fileURLToPath(new URL('../fixtures/table-paragraph-layout.pptx', import.meta.url));
const STYLE_ID = '{6E25E649-3F16-4E02-A733-19D2CDBF48F0}';
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const border = (color: string) =>
	`<a:ln w="12700"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:ln>`;
const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${STYLE_ID}"><a:tblStyle styleId="${STYLE_ID}" styleName="Crossed"><a:wholeTbl><a:tcTxStyle><a:fontRef idx="minor"/><a:schemeClr val="dk1"/></a:tcTxStyle><a:tcStyle><a:tcBdr><a:tl2br>${border('FF0000')}</a:tl2br><a:tr2bl>${border('0000FF')}</a:tr2bl></a:tcBdr><a:fill><a:noFill/></a:fill></a:tcStyle></a:wholeTbl></a:tblStyle></a:tblStyleLst>`;
const cell = (text: string) =>
	`<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table 1"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="4572000" cy="370840"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr><a:tableStyleId>${STYLE_ID}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="2286000"/><a:gridCol w="2286000"/></a:tblGrid><a:tr h="370840">${cell('A1')}${cell('B1')}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

async function deck(): Promise<ArrayBuffer> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', SLIDE);
	zip.file('ppt/tableStyles.xml', STYLES);
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

async function save(bytes: ArrayBuffer): Promise<ArrayBuffer> {
	const handler = new PptxHandler();
	const data = await handler.load(bytes);
	for (const slide of data.slides) slide.isDirty = true;
	const saved = await handler.save(data.slides);
	return saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength) as ArrayBuffer;
}

async function expectSaved(bytes: ArrayBuffer): Promise<void> {
	const zip = await JSZip.loadAsync(bytes);
	const styles = await zip.file('ppt/tableStyles.xml')!.async('string');
	const style =
		styles.match(/<a:tblStyle\b[^>]*styleName="Crossed"[\s\S]*?<\/a:tblStyle>/)?.[0] ?? '';
	expect(style).toMatch(/<a:tl2br>[\s\S]*?val="FF0000"[\s\S]*?<\/a:tl2br>/);
	expect(style).toMatch(/<a:tr2bl>[\s\S]*?val="0000FF"[\s\S]*?<\/a:tr2bl>/);
	const slide = await zip.file('ppt/slides/slide1.xml')!.async('string');
	expect(slide).toContain(`<a:tableStyleId>${STYLE_ID}</a:tableStyleId>`);
}

describe('table style diagonal borders through a dirty save', () => {
	it('keeps the style-level tl2br and tr2bl borders', async () => {
		await expectSaved(await save(await deck()));
	});

	it('keeps them through a second dirty save of the saved deck', async () => {
		await expectSaved(await save(await save(await deck())));
	});
});
