/**
 * Chart-space settings a chart edit must keep when the chart part is rewritten: the workbook's
 * 1904 date system (`c:date1904`), rounded chart-area corners (`c:roundedCorners`), a rich title
 * with its manual layout (CT_Title) and a drawing of user shapes over the chart (`c:userShapes`).
 * An untouched chart passes through byte for byte, so these edit the chart's data to force the part
 * to be written, then edit it again from the saved deck.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../index';
import type { ChartPptxElement } from '../../index';
import { requireFixture } from '../require-fixture';

const FIXTURE = requireFixture(
	fileURLToPath(new URL('../fixtures/e2e/chart-data-fidelity.pptx', import.meta.url)),
);
const CHART_PATH = 'ppt/charts/chart3.xml';
const RELS_PATH = 'ppt/charts/_rels/chart3.xml.rels';
const DRAWING_PATH = 'ppt/drawings/drawing9.xml';
const TITLE = `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Quarterly sales</a:t></a:r></a:p></c:rich></c:tx><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.25"/><c:y val="0.03"/></c:manualLayout></c:layout><c:overlay val="1"/></c:title>`;
const DRAWING = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing"><cdr:relSizeAnchor><cdr:from><cdr:x>0.1</cdr:x><cdr:y>0.1</cdr:y></cdr:from><cdr:to><cdr:x>0.3</cdr:x><cdr:y>0.2</cdr:y></cdr:to><cdr:sp macro="" textlink=""><cdr:nvSpPr><cdr:cNvPr id="2" name="Callout"/><cdr:cNvSpPr txBox="1"/></cdr:nvSpPr><cdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></cdr:spPr><cdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Peak</a:t></a:r></a:p></cdr:txBody></cdr:sp></cdr:relSizeAnchor></c:userShapes>`;

async function deck(): Promise<ArrayBuffer> {
	const zip = await JSZip.loadAsync(readFileSync(FIXTURE));
	const chart = await zip.file(CHART_PATH)!.async('string');
	zip.file(
		CHART_PATH,
		chart
			.replace('<c:date1904 val="0"/>', '<c:date1904 val="1"/>')
			.replace('<c:roundedCorners val="0"/>', '<c:roundedCorners val="1"/>')
			.replace(/<c:title>[\s\S]*?<\/c:title>/, TITLE)
			.replace('</c:externalData>', '</c:externalData><c:userShapes r:id="rId9"/>'),
	);
	const rels = await zip.file(RELS_PATH)!.async('string');
	zip.file(
		RELS_PATH,
		rels.replace(
			'</Relationships>',
			'<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes" Target="../drawings/drawing9.xml"/></Relationships>',
		),
	);
	zip.file(DRAWING_PATH, DRAWING);
	const types = await zip.file('[Content_Types].xml')!.async('string');
	zip.file(
		'[Content_Types].xml',
		types.replace(
			'</Types>',
			'<Override PartName="/ppt/drawings/drawing9.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"/></Types>',
		),
	);
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

/** Loads `bytes`, changes the first value of the chart's first series to `value`, and saves. */
async function editAndSave(bytes: ArrayBuffer, value: number): Promise<ArrayBuffer> {
	const handler = new PptxHandler();
	const data = await handler.load(bytes);
	const chart = data.slides[2]?.elements.find(
		(element): element is ChartPptxElement => element.type === 'chart',
	);
	if (!chart?.chartData) throw new Error('expected a chart element on slide 3');
	chart.chartData.series[0]!.values = [value, 25, 7, 31, 18];
	for (const slide of data.slides) slide.isDirty = true;
	const saved = await handler.save(data.slides);
	return saved.buffer.slice(saved.byteOffset, saved.byteOffset + saved.byteLength) as ArrayBuffer;
}

async function expectSaved(bytes: ArrayBuffer, value: number): Promise<void> {
	const zip = await JSZip.loadAsync(bytes);
	const chart = await zip.file(CHART_PATH)!.async('string');
	expect(chart).toContain(`<c:v>${value}</c:v>`);
	expect(chart).toMatch(/<c:date1904 val="1"\s*\/?>/);
	expect(chart).toMatch(/<c:roundedCorners val="1"\s*\/?>/);
	const title = chart.match(/<c:title>[\s\S]*?<\/c:title>/)?.[0] ?? '';
	expect(title).toContain('<a:t>Quarterly sales</a:t>');
	expect(title).toMatch(/<c:manualLayout>[\s\S]*<c:x val="0.25"\s*\/?>[\s\S]*<c:y val="0.03"/);
	expect(title).toMatch(/<c:overlay val="1"\s*\/?>/);
	const id = chart.match(/<c:userShapes r:id="([^"]+)"/)?.[1];
	expect(id).toBeDefined();
	const rels = await zip.file(RELS_PATH)!.async('string');
	const target = rels.match(
		new RegExp(`Id="${id}"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="${id}"`),
	);
	expect(target?.[1] ?? target?.[2]).toBe('../drawings/drawing9.xml');
	expect(await zip.file(DRAWING_PATH)!.async('string')).toContain('<a:t>Peak</a:t>');
}

describe('chart-space settings through a chart edit', () => {
	it('keeps the 1904 date system, rounded corners, the title and user shapes', async () => {
		await expectSaved(await editAndSave(await deck(), 100), 100);
	});

	it('keeps them through a second edit of the saved deck', async () => {
		await expectSaved(await editAndSave(await editAndSave(await deck(), 100), 200), 200);
	});
});
