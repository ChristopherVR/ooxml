// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { chartsIn, loadDocx } from './index';
import { layoutDocumentModel } from './layout/index';
import type { LayoutObject } from './layout/input';
import { createFakeMeasurer } from './layout/measure';

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const DRAWING = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<cdr:relSizeAnchor><cdr:from><cdr:x>0.1</cdr:x><cdr:y>0.1</cdr:y></cdr:from><cdr:to><cdr:x>0.5</cdr:x><cdr:y>0.3</cdr:y></cdr:to>
<cdr:sp macro="" textlink=""><cdr:nvSpPr><cdr:cNvPr id="2" name="TextBox 1"/><cdr:cNvSpPr txBox="1"/></cdr:nvSpPr><cdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="wedgeRectCallout"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFC000"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln></cdr:spPr><cdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1000"/><a:t>Record quarter</a:t></a:r></a:p></cdr:txBody></cdr:sp>
</cdr:relSizeAnchor></c:userShapes>`;

/** The Word chart fixture with a callout drawn over its chart. */
async function chartWithShapes(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(
		readFileSync(path.join(import.meta.dirname, '__fixtures__/chart.docx')),
	);
	const chart = (await zip.file('word/charts/chart1.xml')!.async('string')).replace(
		'</c:chartSpace>',
		`<c:userShapes xmlns:r="${RELATIONSHIPS}" r:id="rId9"/></c:chartSpace>`,
	);
	const rels = (await zip.file('word/charts/_rels/chart1.xml.rels')!.async('string')).replace(
		'</Relationships>',
		`<Relationship Id="rId9" Type="${RELATIONSHIPS}/chartUserShapes" Target="../drawings/drawing1.xml"/></Relationships>`,
	);
	zip.file('word/charts/chart1.xml', chart);
	zip.file('word/charts/_rels/chart1.xml.rels', rels);
	zip.file('word/drawings/drawing1.xml', DRAWING);
	return zip.generateAsync({ type: 'uint8array' });
}

/** Every laid-out object that paints a chart, wherever the page holds it. */
function paintedCharts(value: unknown, out: LayoutObject[] = []): LayoutObject[] {
	if (!value || typeof value !== 'object') return out;
	const object = value as Partial<LayoutObject>;
	if (object.chart?.svg?.includes('data-chart-series')) out.push(object as LayoutObject);
	for (const child of Object.values(value)) paintedCharts(child, out);
	return out;
}

describe('shapes drawn over a Word chart', () => {
	it('reads the chart drawing part', async () => {
		const { model } = await loadDocx(await chartWithShapes());
		const chart = chartsIn(model.blocks)[0]!;
		expect(chart.issues).toEqual([]);
		expect(chart.userShapes).toHaveLength(1);
		expect(chart.userShapes?.[0]?.shapes[0]?.geometry).toBe('wedgeRectCallout');
	});

	it('paints the callout over the chart with its text laid out in Print Layout', async () => {
		const { model } = await loadDocx(await chartWithShapes());
		const { pages } = layoutDocumentModel(model, createFakeMeasurer());
		const [painted] = paintedCharts(pages);
		const svg = painted?.chart?.svg ?? '';
		expect(svg).toContain('data-chart-series');
		// The callout comes after the chart's own drawing, so it is drawn on top.
		const callout = svg.search(/fill="#FFC000"[^>]*stroke="#C00000"/);
		expect(callout).toBeGreaterThan(svg.lastIndexOf('data-chart-series'));
		const [box] = painted?.groupTextBoxes ?? [];
		const text = box?.layout.blocks
			.flatMap((block) => (block.kind === 'paragraph' ? block.lines : []))
			.flatMap((line) => line.fragments.map((fragment) => fragment.text))
			.join('');
		expect(text).toBe('Record quarter');
		// The text box sits on the callout: 10% in from the left of the chart, 10% down.
		expect(box?.xPx).toBeCloseTo((painted?.widthPx ?? 0) * 0.1, 0);
		expect(box?.yPx).toBeCloseTo((painted?.heightPx ?? 0) * 0.1, 0);
	});

	it('paints the chart alone when it has no shapes over it', async () => {
		const { model } = await loadDocx(
			new Uint8Array(readFileSync(path.join(import.meta.dirname, '__fixtures__/chart.docx'))),
		);
		const { pages } = layoutDocumentModel(model, createFakeMeasurer());
		const [painted] = paintedCharts(pages);
		expect(painted?.chart?.svg).toMatch(/^<svg [^>]*role="img"/);
		expect(painted?.groupTextBoxes).toBeUndefined();
	});
});
