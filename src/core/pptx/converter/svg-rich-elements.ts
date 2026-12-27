import { drawingShapeFillOpacity, drawingShapeLabelColor } from '../../diagram/drawing-label-color';
import { drawingShapeTextFrame } from '../../diagram/drawing-text-frame';
import { buildChartGradientDef, chartGradientMarkup } from '../../drawingml';
import { at } from '../../geometry/indexed';
import { evaluatePresetShape } from '../../geometry/preset-shape-evaluator';
import { officeFontVerticalMetrics } from '../../text/font-metrics/vertical-metrics';
import { wrapStyledRuns } from '../../text/wrap-styled-runs';
import { EMU_PER_PIXEL, EMU_PER_POINT } from '../../units/constants';
import { finiteNumberText as num } from '../../units/finite';
import { customGeometryPathsInPixels } from '../core/geometry/custom-geometry';
import type { PptxChartSeries } from '../core/types/chart';
import type {
	ChartPptxElement,
	ContentPartPptxElement,
	MediaPptxElement,
	Model3DPptxElement,
	OlePptxElement,
	SmartArtPptxElement,
	ZoomPptxElement,
} from '../core/types/elements';
import type { PptxSmartArtDrawingShape } from '../core/types/smart-art';
import type { Pptx3DScene } from '../core/types/';
import type { TextStyle } from '../core/types/text';
import {
	POWERPOINT_SINGLE_LINE_PITCH,
	powerPointBaseline,
	powerPointDescent,
} from '../core/utils/powerpoint-baseline';
import { isDefaultSmartArtLabelScene } from '../core/utils/smartart-quick-style-3d';
import { relayoutSmartArt } from '../core/utils/smartart-relayout';
import { isParagraphSeparatorSegment } from '../core/utils/text-segment-paragraph-break';
import { renderFunnelChartSvg } from './svg-chart-extended';
import { escapeSvgXml as esc } from './svg-xml';
import {
	svgEastAsianBreaks,
	type SvgTextMeasurer,
	type SvgTextWidthOverride,
} from './svg-text-lines';

function color(series: PptxChartSeries, index: number): string {
	const palette = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'];
	return series.color ?? at(palette, index % palette.length);
}

function chartValues(element: ChartPptxElement): number[] {
	return element.chartData?.series.flatMap((series) => series.values).filter(Number.isFinite) ?? [];
}

function renderBars(element: ChartPptxElement, x: number, y: number, w: number, h: number): string {
	const data = element.chartData!;
	const values = chartValues(element);
	const min = Math.min(0, ...values);
	const max = Math.max(0, ...values);
	const span = max - min || 1;
	const zeroY = y + (max / span) * h;
	const categoryCount = Math.max(
		data.categories.length,
		...data.series.map((s) => s.values.length),
		1,
	);
	const clusterWidth = w / categoryCount;
	const barWidth = (clusterWidth * 0.72) / Math.max(data.series.length, 1);
	const parts = [
		`<line x1="${num(x)}" y1="${num(zeroY)}" x2="${num(x + w)}" y2="${num(zeroY)}" stroke="#666666" />`,
	];
	data.series.forEach((series, seriesIndex) => {
		series.values.forEach((value, categoryIndex) => {
			const valueY = y + ((max - value) / span) * h;
			parts.push(
				`<rect data-chart-mark="bar" x="${num(x + categoryIndex * clusterWidth + clusterWidth * 0.14 + seriesIndex * barWidth)}" y="${Math.min(valueY, zeroY)}" width="${Math.max(barWidth - 1, 1)}" height="${Math.max(Math.abs(zeroY - valueY), 0.5)}" fill="${esc(color(series, seriesIndex))}" />`,
			);
		});
	});
	return parts.join('');
}

function renderLines(
	element: ChartPptxElement,
	x: number,
	y: number,
	w: number,
	h: number,
): string {
	const data = element.chartData!;
	const values = chartValues(element);
	const min = Math.min(...values);
	const max = Math.max(...values);
	const span = max - min || 1;
	return data.series
		.map((series, seriesIndex) => {
			const denominator = Math.max(series.values.length - 1, 1);
			const points = series.values
				.map((value, index) => `${x + (index / denominator) * w},${y + ((max - value) / span) * h}`)
				.join(' ');
			return `<polyline data-chart-mark="line" points="${points}" fill="none" stroke="${esc(color(series, seriesIndex))}" stroke-width="2" />`;
		})
		.join('');
}

function polar(cx: number, cy: number, radius: number, angle: number): [number, number] {
	const radians = ((angle - 90) * Math.PI) / 180;
	return [cx + radius * Math.cos(radians), cy + radius * Math.sin(radians)];
}

function renderPie(element: ChartPptxElement, x: number, y: number, w: number, h: number): string {
	const series = element.chartData!.series[0];
	if (!series) {
		return '';
	}
	const values = series.values.map((value) => Math.max(value, 0));
	const total = values.reduce((sum, value) => sum + value, 0);
	if (total <= 0) {
		return '';
	}
	const cx = x + w / 2;
	const cy = y + h / 2;
	const radius = Math.max(Math.min(w, h) / 2, 1);
	let angle = 0;
	return values
		.map((value, index) => {
			const sweep = (value / total) * 360;
			const [sx, sy] = polar(cx, cy, radius, angle);
			const [ex, ey] = polar(cx, cy, radius, angle + sweep);
			const pointColor = series.dataPoints?.find((point) => point.idx === index)?.spPr?.fillColor;
			const path = `<path data-chart-mark="slice" d="M ${num(cx)} ${num(cy)} L ${sx} ${sy} A ${radius} ${radius} 0 ${sweep > 180 ? 1 : 0} 1 ${ex} ${ey} Z" fill="${esc(color({ ...series, color: pointColor ?? series.color }, index))}" />`;
			angle += sweep;
			return path;
		})
		.join('');
}

export function renderChartSvg(element: ChartPptxElement): string | null {
	const data = element.chartData;
	if (!data || data.series.length === 0 || chartValues(element).length === 0) {
		return null;
	}
	const titleHeight = data.title ? Math.min(element.height * 0.16, 28) : 0;
	const x = Math.max(element.width * 0.08, 8);
	const y = titleHeight + Math.max(element.height * 0.06, 6);
	const w = Math.max(element.width - x * 1.5, 1);
	const h = Math.max(element.height - y - Math.max(element.height * 0.1, 10), 1);
	const pie =
		data.chartType === 'pie' || data.chartType === 'pie3D' || data.chartType === 'doughnut';
	const line =
		data.chartType === 'line' || data.chartType === 'line3D' || data.chartType === 'scatter';
	const marks =
		data.chartType === 'funnel'
			? renderFunnelChartSvg(element, x, y, w, h)
			: pie
				? renderPie(element, x, y, w, h)
				: line
					? renderLines(element, x, y, w, h)
					: renderBars(element, x, y, w, h);
	const title = data.title
		? `<text x="${element.width / 2}" y="${Math.max(titleHeight * 0.75, 14)}" text-anchor="middle" font-family="Arial" font-size="14" fill="#222222">${esc(data.title)}</text>`
		: '';
	return `<g data-pptx-element="chart" data-chart-type="${esc(data.chartType)}"><rect width="${num(element.width)}" height="${num(element.height)}" fill="#FFFFFF" />${title}${marks}</g>`;
}

function smartArtGeometry(shape: PptxSmartArtDrawingShape, fill: string, stroke: string): string {
	const { width, height } = shape;
	const fillOpacity = drawingShapeFillOpacity(shape);
	const fillOpacityAttr = fillOpacity === undefined ? '' : ` fill-opacity="${fillOpacity}"`;
	const strokeWidth =
		shape.strokeWidth === undefined ? 1 : shape.strokeWidth * (EMU_PER_POINT / EMU_PER_PIXEL);
	const paint = (color: string, line: string) =>
		`fill="${esc(color)}"${fillOpacityAttr} stroke="${esc(line)}" stroke-width="${num(strokeWidth, 1)}"`;
	const customPaths = shape.customGeometryPaths;
	if (customPaths?.length) {
		const paths = customGeometryPathsInPixels(customPaths, width, height);
		return paths
			.map(
				({ d, fillMode, stroke: hasStroke }) =>
					`<path d="${esc(d)}" ${paint(fillMode === 'none' ? 'none' : fill, hasStroke === false ? 'none' : stroke)} />`,
			)
			.join('');
	}
	const geometry = evaluatePresetShape(
		shape.shapeType === 'oval' ? 'ellipse' : (shape.shapeType ?? 'rect'),
		width,
		height,
		shape.shapeAdjustments,
	);
	if (!geometry?.paths.length)
		return `<rect width="${num(width)}" height="${num(height)}" ${paint(fill, stroke)} />`;
	return geometry.paths
		.map(
			({ d, fill: mode, stroke: hasStroke }) =>
				`<path d="${esc(d)}" ${paint(mode === 'none' ? 'none' : fill, hasStroke === false ? 'none' : stroke)} />`,
		)
		.join('');
}

interface SmartArtSvgTextMetrics {
	measureText?: SvgTextMeasurer | undefined;
	substituteTextWidth?: SvgTextWidthOverride | undefined;
	/** Puts a shape's effects around its outline, before its text is drawn. */
	paintShape?: (outline: string, shape: PptxSmartArtDrawingShape) => string;
}

function fallbackAdvanceAttribute(
	override: SvgTextWidthOverride | undefined,
	text: string,
	font: Parameters<SvgTextMeasurer>[1],
): string {
	const width = override?.(text, font);
	return width !== undefined && Number.isFinite(width) && width > 0
		? ` textLength="${width}" lengthAdjust="spacingAndGlyphs"`
		: '';
}

function renderSmartArtShape(
	shape: PptxSmartArtDrawingShape,
	shapes: readonly PptxSmartArtDrawingShape[],
	index: number,
	defaultFontFamily: string,
	gradientId: string,
	metrics: SmartArtSvgTextMetrics,
): string {
	const gradient =
		!shape.fillNone && shape.fillGradientStops?.length
			? chartGradientMarkup(
					buildChartGradientDef(gradientId, {
						type: shape.fillGradientType ?? 'linear',
						stops: shape.fillGradientStops,
						...(shape.fillGradientAngle !== undefined && { angle: shape.fillGradientAngle }),
					}),
				)
			: undefined;
	const fill = shape.fillNone
		? 'none'
		: gradient
			? `url(#${gradientId})`
			: (shape.fillColor ?? '#4472C4');
	const stroke = shape.strokeColor ?? 'none';
	const { x, y, width, height } = shape;
	const transform = shape.rotation
		? ` transform="rotate(${num(shape.rotation)} ${num(x + width / 2)} ${num(y + height / 2)})"`
		: '';
	const flip =
		shape.flipHorizontal || shape.flipVertical
			? ` translate(${num(shape.flipHorizontal ? width : 0)} ${num(shape.flipVertical ? height : 0)}) scale(${shape.flipHorizontal ? -1 : 1} ${shape.flipVertical ? -1 : 1})`
			: '';
	const geometry = smartArtGeometry(shape, fill, stroke);
	const body = `<g transform="translate(${num(x)} ${num(y)})${flip}">${metrics.paintShape?.(geometry, shape) ?? geometry}</g>`;
	const color = shape.fontColor ?? drawingShapeLabelColor(shape, shapes, index, fill, '#000000');
	const text = renderSmartArtLabel(shape, shape.fontFamily ?? defaultFontFamily, color, metrics);
	const defs = gradient ? `<defs>${gradient}</defs>` : '';
	const frame = drawingShapeTextFrame(shape);
	if (!transform || !frame.authored)
		return `<g data-smartart-shape="${esc(shape.id)}"${transform}>${defs}${body}${text}</g>`;
	// A text frame of its own is on the canvas, outside the shape's turn, with its own.
	const turn = shape.textFrameRotation
		? ` transform="rotate(${num(shape.textFrameRotation)} ${num(frame.x + frame.width / 2)} ${num(frame.y + frame.height / 2)})"`
		: '';
	return `<g data-smartart-shape="${esc(shape.id)}">${defs}<g${transform}>${body}</g>${turn ? `<g${turn}>${text}</g>` : text}</g>`;
}

function renderSmartArtLabel(
	shape: PptxSmartArtDrawingShape,
	fontFamily: string,
	color: string,
	{ measureText, substituteTextWidth }: SmartArtSvgTextMetrics,
): string {
	if (!shape.text) return '';
	const frame = drawingShapeTextFrame(shape);
	const bullets = renderSmartArtBulletLabel(shape, frame, fontFamily, color, substituteTextWidth);
	if (bullets !== undefined) return bullets;
	const fontSize = shape.fontSize ?? 12;
	const fontWeight =
		shape.fontWeight === undefined ? '' : ` font-weight="${num(shape.fontWeight, 400)}"`;
	const italic = shape.fontStyle === 'italic';
	const fontStyle = italic ? ' font-style="italic"' : '';
	const fontOptions = {
		family: fontFamily,
		size: fontSize,
		bold: (shape.fontWeight ?? 400) >= 600,
		italic,
	};
	const pitch =
		shape.lineHeight ?? fontSize * POWERPOINT_SINGLE_LINE_PITCH * (shape.lineHeightRatio ?? 1);
	const font = officeFontVerticalMetrics(fontFamily);
	const descent = font && powerPointDescent(fontSize, font);
	const baseline = powerPointBaseline(pitch, fontSize, descent);
	const lines =
		measureText && frame.authored && shape.textWrap !== 'none'
			? wrapStyledRuns(
					[{ text: shape.text }],
					frame.width,
					(text) => measureText(text, fontOptions),
					{
						breakWords: true,
						eastAsianBreaks: ({ text }) => svgEastAsianBreaks()({ text, style: {} }),
					},
				).map((line) => line.map((segment) => segment.text).join(''))
			: shape.text.split('\n');
	const room = frame.height - pitch * lines.length;
	const top =
		frame.y +
		(shape.textVerticalAnchor === 't' ? 0 : shape.textVerticalAnchor === 'b' ? room : room / 2);
	const anchor = shape.textAlign === 'l' ? 'start' : shape.textAlign === 'r' ? 'end' : 'middle';
	const x = frame.x + (anchor === 'start' ? 0 : anchor === 'end' ? frame.width : frame.width / 2);
	return lines
		.map(
			(line, index) =>
				`<text x="${num(x)}" y="${num(top + baseline + index * pitch)}" text-anchor="${anchor}" font-family="${esc(fontFamily)}" font-size="${num(fontSize, 12)}"${fontWeight}${fontStyle}${fallbackAdvanceAttribute(substituteTextWidth, line, fontOptions)} fill="${esc(color)}">${esc(line)}</text>`,
		)
		.join('');
}

function renderSmartArtBulletLabel(
	shape: PptxSmartArtDrawingShape,
	frame: ReturnType<typeof drawingShapeTextFrame>,
	fontFamily: string,
	color: string,
	substituteTextWidth: SvgTextWidthOverride | undefined,
): string | undefined {
	const segments = shape.textSegments;
	if (!segments?.some((segment) => segment.bulletInfo?.char && !segment.bulletInfo.none))
		return undefined;
	const emptyRow = (paragraphStart: boolean) => ({
		text: '',
		size: shape.fontSize ?? 12,
		indent: 0,
		paragraphStart,
		style: undefined as TextStyle | undefined,
	});
	const rows = [emptyRow(true)];
	for (const segment of segments) {
		if (isParagraphSeparatorSegment(segment) || segment.isLineBreak) {
			rows.push(emptyRow(!segment.isLineBreak));
			continue;
		}
		const row = rows[rows.length - 1]!;
		if (!row.text) {
			row.size = segment.style.fontSize ?? row.size;
			row.style = segment.paragraphProperties ?? segment.style;
			const bullet = segment.bulletInfo;
			if (bullet?.char && !bullet.none) {
				row.indent = (Math.max(0, (segment.paragraphLevel ?? 1) - 1) * row.size) / 2;
				if (!segment.text.startsWith(bullet.char)) row.text = bullet.char;
			}
		}
		row.text += segment.text;
	}
	const lines = rows.map(({ size, style, ...row }, index) => ({
		...row,
		size,
		pitch:
			style?.lineSpacingExactPt === undefined
				? size * POWERPOINT_SINGLE_LINE_PITCH * (style?.lineSpacing ?? shape.lineHeightRatio ?? 1)
				: (style.lineSpacingExactPt * EMU_PER_POINT) / EMU_PER_PIXEL,
		before: row.paragraphStart ? (style?.paragraphSpacingBefore ?? 0) : 0,
		after: rows[index + 1]?.paragraphStart ? (style?.paragraphSpacingAfter ?? 0) : 0,
	}));
	const totalHeight = lines.reduce((sum, line) => sum + line.pitch + line.before + line.after, 0);
	const free = frame.height - totalHeight;
	let y =
		frame.y +
		(shape.textVerticalAnchor === 't' ? 0 : shape.textVerticalAnchor === 'b' ? free : free / 2);
	const align = shape.textAlign === 'r' ? 'end' : shape.textAlign === 'ctr' ? 'middle' : 'start';
	const x =
		frame.x +
		(align === 'end'
			? frame.width
			: align === 'middle'
				? frame.width / 2
				: frame.authored || shape.textInsetLeft !== undefined
					? 0
					: frame.width * 0.04);
	const metrics = officeFontVerticalMetrics(fontFamily);
	return lines
		.map(({ text, size, indent, pitch, before, after }) => {
			y += before;
			const baseline =
				y + powerPointBaseline(pitch, size, metrics && powerPointDescent(size, metrics));
			y += pitch + after;
			const advance = fallbackAdvanceAttribute(substituteTextWidth, text, {
				family: fontFamily,
				size,
				bold: false,
				italic: false,
			});
			return `<text x="${num(x + indent)}" y="${num(baseline)}" text-anchor="${align}" font-family="${esc(fontFamily)}" font-size="${num(size, 12)}"${advance} fill="${esc(color)}">${esc(text)}</text>`;
		})
		.join('');
}

/** Every quick style names a scene; the front camera under the usual light shows nothing of it. */
const isSpatial = (scene: Pptx3DScene | undefined) =>
	scene !== undefined && !isDefaultSmartArtLabelScene(scene);

export function renderSmartArtSvg(
	element: SmartArtPptxElement,
	defaultFontFamily: string,
	gradientPrefix: string,
	metrics: SmartArtSvgTextMetrics = {},
): string | null {
	const data = element.smartArtData;
	if (!data) return null;
	const shapes = data.drawingShapes?.length
		? data.drawingShapes
		: relayoutSmartArt(data, element.width, element.height);
	if (shapes.length === 0) return null;
	const chrome = data.chrome;
	const flatProjection =
		isSpatial(data.quickStyle?.scene3d) ||
		shapes.some((shape) => isSpatial(shape.scene3d) || shape.shape3d || shape.text3d);
	const background = chrome?.backgroundColor
		? `<rect width="${num(element.width)}" height="${num(element.height)}" fill="${esc(chrome.backgroundColor)}" stroke="${esc(chrome.outlineColor ?? 'none')}" stroke-width="${num(chrome.outlineWidth)}" />`
		: '';
	const drawing = shapes
		.map((shape, index) =>
			renderSmartArtShape(
				shape,
				shapes,
				index,
				defaultFontFamily,
				`${gradientPrefix}-${index}`,
				metrics,
			),
		)
		.join('');
	return `<g data-pptx-element="smartArt"${flatProjection ? ' data-flat-smartart="true"' : ''}>${background}${drawing}</g>`;
}

function previewImage(
	source: string | undefined,
	kind: string,
	width: number,
	height: number,
): string | null {
	if (!source || !source.startsWith('data:image/')) {
		return null;
	}
	return `<image data-pptx-element="${esc(kind)}" width="${num(width)}" height="${num(height)}" preserveAspectRatio="none" href="${esc(source)}" />`;
}

export function renderMediaPreviewSvg(element: MediaPptxElement): string | null {
	return previewImage(element.posterFrameData, 'media', element.width, element.height);
}

export function renderOlePreviewSvg(element: OlePptxElement): string | null {
	return previewImage(
		element.previewImageData ?? element.previewImage,
		'ole',
		element.width,
		element.height,
	);
}

export function renderModel3DPreviewSvg(element: Model3DPptxElement): string | null {
	return previewImage(
		element.posterImage ?? element.svgData ?? element.imageData,
		'model3d',
		element.width,
		element.height,
	);
}

export function renderContentPartSvg(element: ContentPartPptxElement): string | null {
	if (!element.inkStrokes?.length) {
		return null;
	}
	const strokes = element.inkStrokes
		.map(
			(stroke) =>
				`<path data-content-part="ink" d="${esc(stroke.path)}" fill="none" stroke="${esc(stroke.color)}" stroke-width="${num(stroke.width, 1)}" stroke-opacity="${num(stroke.opacity, 1)}" stroke-linecap="round" stroke-linejoin="round" />`,
		)
		.join('');
	return `<g data-pptx-element="contentPart">${strokes}</g>`;
}

export function renderZoomPreviewSvg(element: ZoomPptxElement): string | null {
	return previewImage(element.svgData ?? element.imageData, 'zoom', element.width, element.height);
}
