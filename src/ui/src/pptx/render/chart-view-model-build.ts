/**
 * chart-view-model-build.ts: `buildChartViewModel` and the post-passes every
 * chart kind's view-model goes through (legend entries, area fills, user-shape
 * overlay, manual layouts). Split out of `chart-view-model.ts`, which
 * re-exports everything here.
 *
 * @module chart-view-model-build
 */
/* eslint-disable one-var -- this module predates the rule and combining every
   sibling `const`/`let` in a function into one comma-list (oxlint's own
   `--fix` cannot do this safely once a non-declaration statement sits between
   them) would churn geometry code far beyond this change's scope. */

import {
	applyChartElementFormats,
	withElementFormatLabelBoxes,
} from './chart-format/chart-format-render';
import { withChartPartIndexes } from './chart-format/chart-series-selection';
import { withCheckedPaints } from 'ooxml-core/pptx';
import type { ChartPptxElement, PptxChartData, PptxElement } from 'ooxml-core/pptx';

import { applyChart3DDepth } from './chart-3d-depth';
import { chartAreaCornerRadius, chartAreaFill, plotAreaFill } from './chart-area-fill';
import { withAutoTitle } from './chart-auto-title';
import { buildCartesianViewModel } from './chart-cartesian';
import { buildComboViewModel, buildStockViewModel } from './chart-combo-stock';
import { labelsBesideTable } from './chart-data-table-metrics';
import { applyDataPointPictureFills } from './chart-datapoint-picture-fills';
import { buildBoxWhiskerViewModel, buildHistogramViewModel } from './chart-distribution';
import { buildFunnelViewModel, buildSunburstViewModel } from './chart-funnel-sunburst';
import { withGradientFills } from './chart-gradient-defs';
import { splitLabelLines } from './chart-label-lines';
import { applyLegendEntryOverrides } from './chart-legend-entries';
import { manualLayoutOf } from './chart-manual-layout';
import { buildOfPieViewModel } from './chart-ofpie';
import { buildSurfaceViewModel, buildTreemapViewModel } from './chart-surface-treemap';
import { resolveChartTextStyle, withChartTextDefaults } from './chart-text-defaults';
import { withChartTitleBand } from './chart-title-band';
import { resolveChartTitleRunSpans } from './chart-title-runs';
import { fitTitleBand, resolveChartTitleTextStyle } from './chart-title-style';
import { buildChartUserShapeOverlay } from './chart-user-shape-overlay';
import { withResolvedPalette } from './chart-style-palette';
import { resolveChartKind } from './chart-view-model-kinds';
import type { SupportedChartKind } from './chart-view-model-kinds';
import { withManualLayouts } from './chart-view-model-manual';
import { buildFallbackViewModel, buildPieViewModel } from './chart-view-model-pie';
import { buildPie3DViewModel } from './chart-view-model-pie3d';
import { buildRadarViewModel } from './chart-view-model-radar';
import type { ChartViewModel } from './chart-view-model-types';
import { buildRegionMapViewModel, buildWaterfallViewModel } from './chart-waterfall-map';

// ─────────────────────────────────────────────────────────────────────────────
// Main view-model builder
// ─────────────────────────────────────────────────────────────────────────────

export function buildChartViewModel(source: PptxElement): ChartViewModel {
	// The colours reach SVG attributes in every binding, so what is none gives way to the palette.
	const element =
		source.type === 'chart' && source.chartData
			? withChartData(source, withCheckedPaints(source.chartData))
			: source;
	const built = buildChartViewModelInner(element);
	const inner =
		element.type === 'chart' && element.chartData
			? withChartPartIndexes(built, element.chartData)
			: built;
	// Transparency, effects and element boxes from the Format panes / each element's c:spPr.
	// Also strips the build-time axis-line tags, so it runs for every chart.
	const vm =
		element.type === 'chart'
			? applyChartElementFormats(
					inner,
					element.chartData ?? { chartType: 'bar', categories: [], series: [] },
					element.id,
				)
			: inner;
	// A label with a line break (a "\n" `c:separator`) paints as one `<text>` per
	// line in every binding; single-line labels pass through untouched.
	return vm.dataLabels.some((label) => label.text.includes('\n'))
		? { ...vm, dataLabels: vm.dataLabels.flatMap(splitLabelLines) }
		: vm;
}

const withChartData = (element: ChartPptxElement, chartData: PptxChartData): ChartPptxElement =>
	element.chartData === chartData ? element : { ...element, chartData };

function buildChartViewModelInner(element: PptxElement): ChartViewModel {
	if (element.type !== 'chart') {
		return buildFallbackViewModel(element.width, element.height, 'Chart');
	}
	const chartEl = element as ChartPptxElement,
		// Resolved once here (chart-style-palette.ts), so every binding paints one colour cycle.
		chartData = chartEl.chartData
			? withResolvedPalette(
					withChartTextDefaults(withAutoTitle(withElementFormatLabelBoxes(chartEl.chartData))),
				)
			: chartEl.chartData;

	if (!chartData || chartData.series.length === 0) {
		return buildFallbackViewModel(element.width, element.height, chartData?.title ?? 'Chart');
	}

	const chartType = chartData.chartType ?? 'bar',
		kind = resolveChartKind(chartType);

	if (kind === 'unsupported') {
		return buildFallbackViewModel(element.width, element.height, chartData.title ?? chartType);
	}

	const longestLen = chartData.series.reduce((m, s) => Math.max(m, s.values.length), 0),
		categoryLabels =
			chartData.categories.length > 0
				? chartData.categories
				: Array.from({ length: longestLen }, (_, i) => String(i + 1));

	// Pie-of-pie / bar-of-pie splits one series across a primary + secondary plot.
	if (chartType === 'ofPie') {
		return finishViewModel(
			buildOfPieViewModel(element, chartData, categoryLabels),
			chartData,
			element,
		);
	}

	// A 3-D pie is laid out by the chart painter's shared geometry (plot layout, wall, labels).
	if (chartType === 'pie3D') {
		return finishViewModel(
			buildPie3DViewModel(element, chartData, categoryLabels),
			chartData,
			element,
		);
	}

	// 3D chart kinds keep their flat geometry but get an oblique depth pass driven
	// by c:view3D so they read as 3D instead of collapsing to a flat plot.
	const flat = buildFlatViewModel(element, chartData, categoryLabels, kind);
	if (is3DChartType(chartType)) {
		const walls = {
			floor: chartData.floor,
			sideWall: chartData.sideWall,
			backWall: chartData.backWall,
		};
		// bar3D's oblique-projection side/end extrusion faces resolve their OWN
		// picture-fill targeting (`c:applyToSides`/`c:applyToEnd`), independent of
		// the front rect's (`withDataPointPictureFills` below); see
		// `chart-3d-depth.ts`'s `barExtrusion`.
		const bar3DPicture =
			chartType === 'bar3D' ? { series: chartData.series, elementId: element.id } : undefined;
		return finishViewModel(
			applyChart3DDepth(flat, chartType, chartData.view3D, walls, chartData.grouping, bar3DPicture),
			chartData,
			element,
		);
	}
	return finishViewModel(flat, chartData, element);
}

/**
 * The post-passes every chart kind's view-model goes through, in order: the
 * font-sized title baseline (`chart-title-band.ts`), the `c:manualLayout`
 * title / legend re-anchoring (on those automatic anchors), the `c:userShapes` overlay, the chart / plot area fills, and the
 * `c:legendEntry` overrides.
 */
function finishViewModel(
	vm: ChartViewModel,
	chartData: PptxChartData,
	frame: { id: string; width: number; height: number },
): ChartViewModel {
	return withLegendEntries(
		withGradientFills(
			withChartAreaFill(
				withDataPointPictureFills(
					withUserShapeOverlay(
						withManualLayouts(withChartTitleBand(vm, chartData), chartData, frame),
						chartData,
					),
					chartData,
					frame.id,
				),
				chartData,
			),
			chartData,
			frame.id,
		),
		chartData,
	);
}

/**
 * Rewrite data-point rects with a `c:dPt/c:pictureOptions` picture fill to
 * `url(#...)` and attach the `<pattern>` defs a binding must render for it
 * (C2-G9 render half). Runs after the user-shape overlay so overlay
 * primitives (which carry no `part`) are never mistaken for data points, and
 * before the legend/area-fill passes since those don't touch `primitives`.
 */
function withDataPointPictureFills(
	vm: ChartViewModel,
	chartData: PptxChartData,
	elementId: string,
): ChartViewModel {
	const { primitives, defs } = applyDataPointPictureFills(chartData, elementId, vm.primitives);
	if (defs.length === 0) {
		return vm;
	}
	return { ...vm, primitives, defs: [...(vm.defs ?? []), ...defs] };
}

/**
 * Apply `c:legendEntry` deletion + text-style overrides to a finished
 * view-model's legend. The single call site every chart kind's `vm.legend`
 * passes through before returning from `buildChartViewModel`; see
 * `chart-legend-entries.ts`.
 */
function withLegendEntries(vm: ChartViewModel, chartData: PptxChartData): ChartViewModel {
	const legend = applyLegendEntryOverrides(
		vm.legend,
		chartData.style?.legendEntries,
		resolveChartTextStyle(chartData, chartData.style?.legendTextStyle),
	);
	return legend === vm.legend ? vm : { ...vm, legend };
}

/**
 * Stamp the resolved chart-area / plot-area fills onto a finished view-model so
 * every binding paints (or skips) the same background rect. A chart that
 * declares `<a:noFill/>` gets `areaFill: undefined` and no rect at all.
 */
function withChartAreaFill(vm: ChartViewModel, chartData: PptxChartData): ChartViewModel {
	const titleRunSpans = resolveChartTitleRunSpans(chartData);
	const titleStyle = resolveChartTitleTextStyle(chartData);
	return {
		...vm,
		// The kinds lay the title baseline out for a 12px title; a style-part
		// title (18.62pt in every built-in style, e.g. PowerPoint's auto
		// "Chart Title") would otherwise poke out of the top of the chart.
		// A turned title is already placed by its turned box.
		...(manualLayoutOf(chartData, 'title') || vm.titleTurn
			? {}
			: fitTitleBand(vm, titleStyle.fontSize)),
		categoryLabels: labelsBesideTable(chartData, { labels: vm.categoryLabels }),
		areaFill: chartAreaFill(chartData),
		areaRadius: chartAreaCornerRadius(chartData),
		titleStyle,
		...(titleRunSpans ? { titleRunSpans } : {}),
		plotFill: plotAreaFill(chartData),
	};
}

/**
 * Append the chart's `c:userShapes` drawing overlay to a finished view-model.
 *
 * The overlay primitives are positioned in the same SVG coordinate space as the
 * chart (`svgWidth` x `svgHeight`) and layered last so they sit above the data
 * marks. Returns the view-model unchanged when the chart has no overlay.
 */
function withUserShapeOverlay(vm: ChartViewModel, chartData: PptxChartData): ChartViewModel {
	const overlay = buildChartUserShapeOverlay(chartData.userShapes, vm.svgWidth, vm.svgHeight);
	if (overlay.length === 0) {
		return vm;
	}
	return {
		...vm,
		primitives: [...vm.primitives, ...overlay],
		userShapes: overlay,
	};
}

/** Whether a chart type carries an inherent 3D depth treatment. */
function is3DChartType(chartType: string): boolean {
	return chartType === 'bar3D' || chartType === 'line3D' || chartType === 'area3D';
}

/** Build the flat (2D) view-model for a resolved chart kind. */
function buildFlatViewModel(
	element: PptxElement,
	chartData: PptxChartData,
	categoryLabels: ReadonlyArray<string>,
	kind: SupportedChartKind,
): ChartViewModel {
	if (kind === 'pie' || kind === 'doughnut') {
		return buildPieViewModel(element, chartData, categoryLabels, kind === 'doughnut');
	}

	if (kind === 'radar') {
		return buildRadarViewModel(element, chartData, categoryLabels);
	}

	if (kind === 'combo') {
		return buildComboViewModel(element, chartData, categoryLabels);
	}
	if (kind === 'stock') {
		return buildStockViewModel(element, chartData, categoryLabels);
	}
	if (kind === 'surface') {
		return buildSurfaceViewModel(element, chartData, categoryLabels);
	}
	if (kind === 'treemap') {
		return buildTreemapViewModel(element, chartData, categoryLabels);
	}
	if (kind === 'waterfall') {
		return buildWaterfallViewModel(element, chartData, categoryLabels);
	}
	if (kind === 'regionMap') {
		return buildRegionMapViewModel(element, chartData, categoryLabels);
	}
	if (kind === 'funnel') {
		return buildFunnelViewModel(element, chartData, categoryLabels);
	}
	if (kind === 'sunburst') {
		return buildSunburstViewModel(element, chartData, categoryLabels);
	}
	if (kind === 'histogram') {
		return buildHistogramViewModel(element, chartData, categoryLabels);
	}
	if (kind === 'boxWhisker') {
		return buildBoxWhiskerViewModel(element, chartData, categoryLabels);
	}

	return buildCartesianViewModel(element, chartData, categoryLabels, kind);
}
