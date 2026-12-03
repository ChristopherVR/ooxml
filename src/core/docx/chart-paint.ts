// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// What a Word chart shows: the shared chart painter's SVG, drawn from the values cached in the
// chart part with the document theme, or a labelled frame naming a family it does not draw.
import {
	chartAccessibleName,
	chartFontSpec,
	chartSpaceKind,
	renderChartSpaceSvg,
	renderChartSummarySvg,
	type ChartSvgOptions,
} from '../chart/index';
import { parseXml, type XmlElement } from '../xml/index';
import { appendSvg } from '../drawingml/svg-elements';
import type { ThemeColorScheme } from '../drawingml/theme-model';
import type { DocxChart } from './chart';
import type { ThemeCatalog } from './theme-model';
import { fontMetrics, type TextMeasurer } from './layout/measure';

function chartMetrics(measurer: TextMeasurer | undefined): Partial<ChartSvgOptions> {
	if (!measurer) return {};
	return {
		measureText(content, font) {
			const spec = chartFontSpec(font);
			return spec ? measurer.widthOf(content, spec) : NaN;
		},
		measureFont(font) {
			const spec = chartFontSpec(font);
			return spec ? fontMetrics(measurer, spec) : undefined;
		},
	};
}

/** The painted chart (`svg`), or only the frame label when the chart is not drawn. */
export interface DocxChartPaint {
	svg?: string;
	/** `Chart`, or `Chart (bubble)` for a family the painter does not draw. */
	label: string;
	/**
	 * What a reader should be told the chart is: the author's alt text (`wp:docPr/@descr`), else the
	 * chart's title (`chartAccessibleName`). Absent when the chart has neither.
	 */
	name?: string;
}

/** The document theme's colour slots as a DrawingML colour scheme. */
export function themeCatalogColorScheme(theme: ThemeCatalog | undefined): ThemeColorScheme {
	const colors: ThemeColorScheme['colors'] = {};
	for (const [slot, value] of Object.entries(theme?.colors ?? {}) as [
		keyof ThemeColorScheme['colors'],
		string | undefined,
	][])
		if (value) colors[slot] = { kind: 'srgb', value: value.replace(/^#/, ''), transforms: [] };
	return { colors };
}

/**
 * Paints a chart at the drawing extent (CSS pixels). Never throws: failures give the frame.
 * `altText` is the drawing's own alt text (`InlineImage.altText`), which names the chart for a
 * reader ahead of its title, in the painted SVG and in {@link DocxChartPaint.name}.
 */
export function docxChartPaint(
	chart: DocxChart | undefined,
	widthPx: number,
	heightPx: number,
	theme?: ThemeCatalog,
	altText?: string,
	measurer?: TextMeasurer,
	shortDateFormat?: string,
): DocxChartPaint {
	const space = chart?.chartSpace;
	const extended = chart?.chartEx;
	if (chart && extended)
		return paintExtended(chart, extended, widthPx, heightPx, theme, altText, measurer);
	if (chart && chart.layoutId) return { label: `Chart (${chart.layoutId})` };
	if (!space) return { label: 'Chart' };
	const kind = chartSpaceKind(space);
	if (!kind.drawn) return { label: kind.type ? `Chart (${kind.type})` : 'Chart' };
	try {
		const fonts = {
			...(theme?.fonts.major.latin ? { major: theme.fonts.major.latin } : {}),
			...(theme?.fonts.minor.latin ? { minor: theme.fonts.minor.latin } : {}),
		};
		const svg = renderChartSpaceSvg(space, {
			width: Math.max(1, Math.round(widthPx)),
			height: Math.max(1, Math.round(heightPx)),
			theme: themeCatalogColorScheme(theme),
			fonts,
			wordAreaAxis: true,
			wordAxisTitleLayout: true,
			...chartMetrics(measurer),
			...(shortDateFormat ? { shortDateFormat } : {}),
			...(altText ? { altText } : {}),
			...(chart.formatting ? { formatting: chart.formatting } : {}),
			...(chart.colorPalette !== undefined ? { colorPalette: chart.colorPalette } : {}),
		});
		return named(chart, altText, { svg, label: chart.title ? `Chart: ${chart.title}` : 'Chart' });
	} catch {
		return { label: kind.type ? `Chart (${kind.type})` : 'Chart' };
	}
}

/** Places one of the chart painter's SVGs inside a shape group. */
export function appendGroupedChart(
	parent: XmlElement,
	chart: DocxChart,
	width: number,
	height: number,
	theme: ThemeCatalog | undefined,
	altText: string | undefined,
	idPrefix: string,
	shortDateFormat?: string,
	measurer?: TextMeasurer,
): void {
	const { svg, label } = docxChartPaint(
		chart,
		width,
		height,
		theme,
		altText,
		measurer,
		shortDateFormat,
	);
	if (!svg) {
		appendSvg(parent, 'rect', { width, height, fill: 'none', stroke: '#767676' });
		appendSvg(parent, 'text', { x: 8, y: 18, 'font-size': 12 }).textContent = label;
		return;
	}
	const root = parseXml(svg).documentElement;
	if (!root) return;
	root.setAttribute('width', String(width));
	root.setAttribute('height', String(height));
	// SVG URL references share an id space even when charts use separate nested viewports.
	for (const element of Array.from(root.getElementsByTagName('*'))) {
		for (const attr of Array.from(element.attributes)) {
			const value =
				attr.name === 'id'
					? `${idPrefix}-${attr.value}`
					: attr.value.replace(/url\(#([^)]*)\)/g, (_, id: string) => `url(#${idPrefix}-${id})`);
			if (value !== attr.value) attr.value = value;
		}
	}
	parent.appendChild(parent.ownerDocument.importNode(root, true));
}

/** The paint with the accessible name the author's alt text, or the chart's title, gives it. */
function named(
	chart: DocxChart,
	altText: string | undefined,
	paint: DocxChartPaint,
): DocxChartPaint {
	const name = chartAccessibleName(chart, altText);
	return name ? { ...paint, name } : paint;
}

/** An extended chart (waterfall, histogram): its summary through the shared painter. */
function paintExtended(
	chart: DocxChart,
	summary: NonNullable<DocxChart['chartEx']>,
	widthPx: number,
	heightPx: number,
	theme?: ThemeCatalog,
	altText?: string,
	measurer?: TextMeasurer,
): DocxChartPaint {
	try {
		const fonts = {
			...(theme?.fonts.major.latin ? { major: theme.fonts.major.latin } : {}),
			...(theme?.fonts.minor.latin ? { minor: theme.fonts.minor.latin } : {}),
		};
		const svg = renderChartSummarySvg(summary, {
			width: Math.max(1, Math.round(widthPx)),
			height: Math.max(1, Math.round(heightPx)),
			theme: themeCatalogColorScheme(theme),
			fonts,
			...chartMetrics(measurer),
			...(altText ? { altText } : {}),
		});
		return named(chart, altText, { svg, label: chart.title ? `Chart: ${chart.title}` : 'Chart' });
	} catch {
		return { label: `Chart (${chart.layoutId ?? 'extended'})` };
	}
}
