// A chart in Print Layout and the PDF export: the chart painter's drawing, and the shapes drawn over
// the chart (`c:userShapes`) on top of it. Such a chart is painted as a Word drawing group, as
// SmartArt is: the chart as one member, its shapes as a group drawn by the Word shape painter, and
// their text laid out as text boxes by the page engine.
import { chartUserShapesDrawing } from '../../chart/user-shapes';
import type { DrawingLine } from '../../drawingml/types';
import { paintDocxChart } from '../chart-engine';
import { CHART_GRAPHIC_URI } from '../chart-model';
import { diagramGroupShape } from '../diagram-shapes';
import type { InlineImage } from '../inline-model';
import type { ShapeSpec } from '../shape-model';
import type { ThemeCatalog } from '../theme-model';
import { EMU_PER_PIXEL } from '../units';
import type { LayoutObject } from './input';
import type { TextMeasurer } from './measure';
import { shapePaint } from './shape-paint';
import type { TextBoxLayouts } from './text-box-layout';

const NO_LINE: DrawingLine = { fill: { kind: 'none' }, widthEmu: 0 };

/** The paint of a chart drawing, with the shapes drawn over it; nothing for any other drawing. */
export function chartPaint(
	image: Pick<InlineImage, 'chart' | 'widthPx' | 'heightPx' | 'altText'>,
	theme?: ThemeCatalog,
	textBoxes?: TextBoxLayouts,
	shortDateFormat?: string,
	measurer?: TextMeasurer,
): Pick<LayoutObject, 'chart' | 'groupTextBoxes'> {
	const { chart, widthPx, heightPx, altText } = image;
	if (!chart) return {};
	const plain = paintDocxChart(chart, widthPx, heightPx, theme, altText, measurer, shortDateFormat);
	if (!chart.userShapes?.length || !plain.svg) return { chart: plain };
	const size = { width: widthPx * EMU_PER_PIXEL, height: heightPx * EMU_PER_PIXEL };
	const prefix = `chart${chart.id ?? ''}`;
	const shapes = diagramGroupShape(
		chartUserShapesDrawing(chart.userShapes, size.width, size.height),
		size,
		theme,
		`${prefix}-`,
	);
	if (!shapes) return { chart: plain };
	const frame = { xPx: 0, yPx: 0, widthPx, heightPx };
	const group: ShapeSpec = {
		preset: 'rect',
		fill: { kind: 'none' },
		line: NO_LINE,
		groupChildren: [
			{
				...frame,
				chart,
				graphicUri: CHART_GRAPHIC_URI,
				...(altText ? { altText } : {}),
			},
			{ ...frame, shape: shapes },
		],
		groupExtent: frame,
		editable: false,
		textEditable: false,
	};
	const paint = shapePaint(
		{ shape: group, widthPx, heightPx },
		theme,
		textBoxes,
		prefix,
		shortDateFormat,
		measurer,
	);
	if (!paint.chart?.svg) return { chart: plain };
	return {
		chart: { ...plain, svg: paint.chart.svg },
		...(paint.groupTextBoxes ? { groupTextBoxes: paint.groupTextBoxes } : {}),
	};
}
