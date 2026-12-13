// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { openPdf } from '../pdf';
import { withChartUserShapes } from './layout/chart-user-shapes';
import type { ChartObject } from './model';
import { exportXlsxPdf } from './pdf-export/index';
import { loadXlsx } from './read';
import { readChartUserShapes } from './read/chart-user-shapes';
import { saveXlsx } from './write';

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">`;
const CALLOUT = `<cdr:sp macro="" textlink=""><cdr:nvSpPr><cdr:cNvPr id="2" name="Callout 1"/><cdr:cNvSpPr txBox="1"/></cdr:nvSpPr><cdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="wedgeRectCallout"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFC000"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln></cdr:spPr><cdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1000"/><a:t>Record quarter</a:t></a:r></a:p></cdr:txBody></cdr:sp>`;
const DRAWING = `${HEAD}<cdr:relSizeAnchor><cdr:from><cdr:x>0.1</cdr:x><cdr:y>0.1</cdr:y></cdr:from><cdr:to><cdr:x>0.5</cdr:x><cdr:y>0.3</cdr:y></cdr:to>${CALLOUT}</cdr:relSizeAnchor></c:userShapes>`;

/** The chart families fixture with a callout drawn over its first chart. */
async function chartWithShapes(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(
		readFileSync(path.join(import.meta.dirname, '__fixtures__/excel-chart-families.xlsx')),
	);
	const chart = (await zip.file('xl/charts/chart1.xml')!.async('string')).replace(
		'</c:chartSpace>',
		`<c:userShapes xmlns:r="${RELATIONSHIPS}" r:id="rId9"/></c:chartSpace>`,
	);
	const rels = (await zip.file('xl/charts/_rels/chart1.xml.rels')!.async('string')).replace(
		'</Relationships>',
		`<Relationship Id="rId9" Type="${RELATIONSHIPS}/chartUserShapes" Target="../drawings/drawing9.xml"/></Relationships>`,
	);
	const types = (await zip.file('[Content_Types].xml')!.async('string')).replace(
		'</Types>',
		'<Override PartName="/xl/drawings/drawing9.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"/></Types>',
	);
	zip.file('xl/charts/chart1.xml', chart);
	zip.file('xl/charts/_rels/chart1.xml.rels', rels);
	zip.file('xl/drawings/drawing9.xml', DRAWING);
	zip.file('[Content_Types].xml', types);
	return zip.generateAsync({ type: 'uint8array' });
}

const chartWithUserShapes = (drawings: readonly { kind: string }[]) =>
	drawings.find(
		(drawing): drawing is ChartObject =>
			drawing.kind === 'chart' && !!(drawing as ChartObject).userShapes,
	);

describe('shapes drawn over an Excel chart', () => {
	it('reads relative and absolute anchors, groups included', () => {
		const group = `<cdr:grpSp><cdr:nvGrpSpPr><cdr:cNvPr id="3" name="Group 2"/><cdr:cNvGrpSpPr/></cdr:nvGrpSpPr><cdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="457200"/></a:xfrm></cdr:grpSpPr>${CALLOUT}</cdr:grpSp>`;
		const picture = `<cdr:pic><cdr:nvPicPr><cdr:cNvPr id="4" name="Picture 3"/><cdr:cNvPicPr/></cdr:nvPicPr></cdr:pic>`;
		const { anchors, skipped } = readChartUserShapes(
			`${HEAD}<cdr:relSizeAnchor><cdr:from><cdr:x>0.1</cdr:x><cdr:y>0.2</cdr:y></cdr:from><cdr:to><cdr:x>0.5</cdr:x><cdr:y>0.6</cdr:y></cdr:to>${CALLOUT}</cdr:relSizeAnchor><cdr:absSizeAnchor><cdr:from><cdr:x>0.25</cdr:x><cdr:y>0.5</cdr:y></cdr:from><cdr:ext cx="914400" cy="457200"/>${group}</cdr:absSizeAnchor><cdr:relSizeAnchor><cdr:from><cdr:x>0</cdr:x><cdr:y>0</cdr:y></cdr:from><cdr:to><cdr:x>1</cdr:x><cdr:y>1</cdr:y></cdr:to>${picture}</cdr:relSizeAnchor></c:userShapes>`,
		);
		expect(skipped).toBe(1);
		expect(anchors).toHaveLength(2);
		expect(anchors[0]).toMatchObject({ from: { x: 0.1, y: 0.2 }, to: { x: 0.5, y: 0.6 } });
		expect(anchors[0]!.node).toMatchObject({ kind: 'shape', geometry: 'wedgeRectCallout' });
		expect(anchors[0]!.node.text?.text).toBe('Record quarter');
		expect(anchors[1]).toMatchObject({ extEmu: { width: 914400, height: 457200 } });
		expect(anchors[1]!.node.kind).toBe('group');
		expect(anchors[1]!.node.children?.[0]?.geometry).toBe('wedgeRectCallout');
	});

	it('paints the shapes over the chart in their anchored place', () => {
		const { anchors } = readChartUserShapes(DRAWING);
		const chart =
			'<svg xmlns="http://www.w3.org/2000/svg" width="400" height="300"><g data-chart-series=""/></svg>';
		const svg = withChartUserShapes(chart, anchors, 400, 300, { scale: 2 });
		expect(withChartUserShapes(chart, undefined, 400, 300)).toBe(chart);
		expect(svg.indexOf('data-chart-series')).toBeLessThan(svg.indexOf('data-chart-user-shapes'));
		expect(svg).toMatch(/fill="#FFC000"/i);
		expect(svg).toContain('>Record</text>');
		// At 200% the callout's corner sits 10% in from the chart's left and top edges, and it
		// spans 40% by 20% of the chart.
		expect(svg).toContain('transform="translate(40 30)"');
		expect(svg).toContain('L 160 60');
		expect(svg.endsWith('</g></svg>')).toBe(true);
	});

	it('reads the drawing from the package, keeps it on save and prints it', async () => {
		const workbook = await loadXlsx(await chartWithShapes());
		const chart = chartWithUserShapes(workbook.sheets.flatMap((sheet) => sheet.drawings));
		expect(chart?.userShapes).toHaveLength(1);
		expect(chart?.userShapes?.[0]?.node.geometry).toBe('wedgeRectCallout');

		const saved = await JSZip.loadAsync(await saveXlsx(workbook));
		expect(await saved.file('xl/drawings/drawing9.xml')?.async('string')).toBe(DRAWING);
		const reopened = await loadXlsx(await saved.generateAsync({ type: 'uint8array' }));
		expect(chartWithUserShapes(reopened.sheets.flatMap((sheet) => sheet.drawings))).toBeDefined();

		const { bytes, report } = await exportXlsxPdf(workbook);
		const pdf = await openPdf(bytes);
		const text: string[] = [];
		for (let index = 0; index < report.pages; index++)
			text.push(...(await pdf.page(index)).spans.map((span) => span.text));
		expect(text.join(' ')).toContain('Record quarter');
	});
});
