import {
	anchorToPixelBox,
	chartView,
	createRefEvaluator,
	inkObjectSvg,
	renderChartSvg,
	shapeSvg,
	type DrawingObject,
} from '../xlsx/index';
import { imageSvg, nestedSvg, pictureUrls } from './svg';
import type { SheetArea } from './sheet-picture';

const MAX_DRAWINGS = 200;

/** The pictures, charts and shapes on the area of the sheet, each in its place. */
export function drawingsSvg({ workbook, sheet, index, range, metrics }: SheetArea): string {
	const url = pictureUrls((part) => workbook.source?.parts.get(part));
	const right = metrics.colLeft(range.end.col) + metrics.colWidth(range.end.col);
	const bottom = metrics.rowTop(range.end.row) + metrics.rowHeight(range.end.row);
	const draw = (drawing: DrawingObject, at: number): string => {
		const box = anchorToPixelBox(sheet, drawing.anchor, metrics);
		if (box.w < 1 || box.h < 1 || box.x > right || box.y > bottom) return '';
		const chart =
			drawing.kind === 'chart'
				? drawing
				: drawing.kind === 'unsupported'
					? drawing.chartEx
					: undefined;
		if (chart) {
			const evaluate = createRefEvaluator(workbook, undefined, { sheet: index });
			const model = chartView(workbook, index, chart, evaluate);
			return nestedSvg(renderChartSvg(model, box.w, box.h), box);
		}
		switch (drawing.kind) {
			case 'image':
				return imageSvg(url(drawing.partName), box, {
					left: drawing.crop?.cropLeft ?? 0,
					top: drawing.crop?.cropTop ?? 0,
					right: drawing.crop?.cropRight ?? 0,
					bottom: drawing.crop?.cropBottom ?? 0,
				});
			case 'model3d':
			case 'embeddedObject':
				return imageSvg(url(drawing.previewPartName), box);
			case 'ink':
				return nestedSvg(inkObjectSvg(drawing, box.w, box.h), box);
			case 'unsupported':
				return drawing.shape
					? nestedSvg(
							shapeSvg(drawing.shape, box.w, box.h, {
								theme: workbook.theme,
								idPrefix: `d${at}_`,
								picture: (part) => {
									const href = url(part);
									return href ? { href } : undefined;
								},
							}),
							box,
						)
					: '';
			default:
				return '';
		}
	};
	return sheet.drawings
		.slice(0, MAX_DRAWINGS)
		.map((drawing, at) => {
			try {
				return draw(drawing, at);
			} catch {
				// One drawing that cannot be drawn leaves the rest of the picture as it is.
				return '';
			}
		})
		.join('');
}
