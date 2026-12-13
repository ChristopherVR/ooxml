import { describe, expect, it } from 'vitest';

import { chartUserShapesDrawing, parseChartUserShapes } from './user-shapes';

const drawing = (anchors: string) =>
	`<c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${anchors}</c:userShapes>`;

const textBox = (xfrm: string) =>
	`<cdr:sp macro="" textlink=""><cdr:nvSpPr><cdr:cNvPr id="2" name="TextBox 1"/><cdr:cNvSpPr txBox="1"/></cdr:nvSpPr><cdr:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></cdr:spPr><cdr:txBody><a:bodyPr wrap="none"/><a:p><a:r><a:t>Peak sales</a:t></a:r></a:p></cdr:txBody></cdr:sp>`;

const XFRM = '<a:xfrm><a:off x="100" y="200"/><a:ext cx="1000" cy="500"/></a:xfrm>';

describe('shapes over a chart', () => {
	it('places a shape between its relative corners, whatever its own offset', () => {
		const read = parseChartUserShapes(
			drawing(
				`<cdr:relSizeAnchor><cdr:from><cdr:x>0.1</cdr:x><cdr:y>0.2</cdr:y></cdr:from><cdr:to><cdr:x>0.6</cdr:x><cdr:y>0.4</cdr:y></cdr:to>${textBox(XFRM)}</cdr:relSizeAnchor>`,
			),
		);
		expect(read.issues).toEqual([]);
		expect(read.anchors).toHaveLength(1);
		const [shape] = chartUserShapesDrawing(read.anchors, 10000, 5000).shapes;
		expect(shape?.frame).toEqual({ x: 1000, y: 1000, width: 5000, height: 1000 });
		expect(shape?.geometry).toBe('rect');
		expect(shape?.fill).toMatchObject({ kind: 'solid' });
		expect(shape?.text?.paragraphs[0]?.runs.map((run) => run.text).join('')).toBe('Peak sales');
	});

	it('sizes an absolute anchor in EMU and maps a group through its child space', () => {
		const ellipse = (id: number, x: number) =>
			`<cdr:sp><cdr:nvSpPr><cdr:cNvPr id="${id}" name="Oval"/><cdr:cNvSpPr/></cdr:nvSpPr><cdr:spPr><a:xfrm><a:off x="${x}" y="0"/><a:ext cx="50" cy="100"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></cdr:spPr></cdr:sp>`;
		const read = parseChartUserShapes(
			drawing(
				`<cdr:absSizeAnchor><cdr:from><cdr:x>0.5</cdr:x><cdr:y>0.5</cdr:y></cdr:from><cdr:ext cx="2000" cy="1000"/><cdr:grpSp><cdr:nvGrpSpPr><cdr:cNvPr id="3" name="Group"/><cdr:cNvGrpSpPr/></cdr:nvGrpSpPr><cdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></cdr:grpSpPr>${ellipse(4, 0)}${ellipse(5, 50)}</cdr:grpSp></cdr:absSizeAnchor>`,
			),
		);
		const frames = chartUserShapesDrawing(read.anchors, 10000, 5000).shapes.map(
			(shape) => shape.frame,
		);
		expect(frames).toEqual([
			{ x: 5000, y: 2500, width: 1000, height: 1000 },
			{ x: 6000, y: 2500, width: 1000, height: 1000 },
		]);
	});

	it('reports a shape with no frame and keeps reading the others', () => {
		const anchor = (shape: string) =>
			`<cdr:relSizeAnchor><cdr:from><cdr:x>0</cdr:x><cdr:y>0</cdr:y></cdr:from><cdr:to><cdr:x>1</cdr:x><cdr:y>1</cdr:y></cdr:to>${shape}</cdr:relSizeAnchor>`;
		const read = parseChartUserShapes(
			drawing(anchor(textBox('')) + anchor(textBox(XFRM))),
			'word/drawings/drawing1.xml',
		);
		expect(read.anchors).toHaveLength(1);
		expect(read.issues).toEqual([
			expect.objectContaining({
				code: 'CHART_DRAWING_SHAPE_UNREADABLE',
				part: 'word/drawings/drawing1.xml',
			}),
		]);
	});
});
