import type { VisioShape } from 'ooxml-core/visio';
import { parseSvgPreview } from '../ribbon/safe-svg';
import { visioChartPainter } from './chart-painter';
import { svgElement } from './render-svg';

/** Pixels per inch the chart is laid out at before it is scaled into the shape's frame. */
const DPI = 96;

const MAP_APPROXIMATION_LABEL =
	'Map outlines here are approximate. Office draws a new map only after it adds map data through its online service.';

/**
 * The chart's labelled frame, drawn while the chart painter loads (`chart-painter.ts`): the viewer
 * draws the page again once it has.
 */
function pendingChart(shape: VisioShape, width: number, height: number): SVGSVGElement {
	const node = svgElement('svg');
	node.setAttribute('role', 'img');
	const title = shape.embeddedObject?.chart.title;
	const label = title ? `Chart: ${title}` : 'Chart';
	node.setAttribute('aria-label', shape.alternativeText || shape.accessibilityTitle || label);
	const frame = svgElement('rect');
	frame.setAttribute('width', String(width * DPI));
	frame.setAttribute('height', String(height * DPI));
	frame.setAttribute('fill', 'none');
	frame.setAttribute('stroke', '#767676');
	frame.setAttribute('vector-effect', 'non-scaling-stroke');
	const text = svgElement('text');
	text.setAttribute('x', '8');
	text.setAttribute('y', '18');
	text.setAttribute('font-size', '12');
	text.setAttribute('fill', '#767676');
	text.textContent = label;
	node.append(frame, text);
	return node;
}

/** The painted chart's SVG, parsed with anything executable removed, and its view box. */
function paintedChart(
	shape: VisioShape,
	paint: NonNullable<ReturnType<typeof visioChartPainter>>,
	width: number,
	height: number,
): { node: SVGSVGElement; viewBox: string | null } | undefined {
	const object = shape.embeddedObject!;
	// The shape's own alt text names the chart, and the painter's `<desc>` reads its data out; the
	// copy below keeps them, so it must also keep `role="img"` for a reader to use either.
	const altText = shape.alternativeText || shape.accessibilityTitle || '';
	const markup = paint(object.chart, Math.round(width * DPI), Math.round(height * DPI), {
		...(altText ? { altText } : {}),
		...(object.chart.type === 'regionMap'
			? { mapApproximationLabel: MAP_APPROXIMATION_LABEL }
			: {}),
	});
	const chart = parseSvgPreview(document, markup);
	if (!chart) return undefined;
	const node = svgElement('svg');
	node.setAttribute('role', 'img');
	const fontFamily = chart.getAttribute('font-family');
	if (fontFamily) node.setAttribute('font-family', fontFamily);
	for (const child of Array.from(chart.childNodes)) node.append(document.importNode(child, true));
	return { node, viewBox: chart.getAttribute('viewBox') };
}

/**
 * An embedded chart object (Insert > Chart) drawn from its own workbook, so it stays sharp at any
 * zoom and follows resizing. Supports both classic `c:chartSpace` charts and Office 2016+ ChartEx
 * (`cx:chartSpace`) charts via the shared SVG painter. The chart's SVG comes from trusted geometry
 * and escaped text and is parsed as a document with anything executable removed. Drawn like a
 * picture: into the shape's y-up frame, flipped back so it reads upright. Until the painter has
 * loaded (a drawing without a chart never loads it) the chart is its labelled frame, marked
 * `data-chart-pending`.
 */
export function renderEmbeddedChart(shape: VisioShape): SVGGElement | undefined {
	const object = shape.embeddedObject;
	if (!object) return undefined;
	const width = object.width ?? shape.width;
	const height = object.height ?? shape.height;
	if (!(width > 0) || !(height > 0)) return undefined;
	const paint = visioChartPainter();
	const painted = paint
		? paintedChart(shape, paint, width, height)
		: { node: pendingChart(shape, width, height), viewBox: null };
	if (!painted) return undefined;
	const { node, viewBox } = painted;
	node.setAttribute('viewBox', viewBox ?? `0 0 ${width * DPI} ${height * DPI}`);
	node.setAttribute('width', String(width));
	node.setAttribute('height', String(height));
	node.setAttribute('preserveAspectRatio', 'none');
	node.setAttribute(
		'transform',
		`translate(${object.x ?? 0} ${(object.y ?? 0) + height}) scale(1 -1)`,
	);
	node.setAttribute('opacity', String(object.opacity ?? 1));
	const group = svgElement('g');
	group.dataset.embeddedChart = '';
	group.dataset.chartType = object.chart.type;
	if (object.chartEx) group.dataset.embeddedChartEx = '';
	if (!paint) group.dataset.chartPending = '';
	group.append(node);
	return group;
}
