import type { PptxChartAxisFormatting, PptxChartData, PptxChartSeries, XmlObject } from '../types';
import { buildGeneratedChartAxis } from './chart-xml-axis-generator';
import {
	GENERATED_CHART_AXIS_IDS,
	resolveChartContainerType,
	type ChartFamily,
} from './chart-xml-container-map';

function addPlotNode(plot: XmlObject, key: string, node: XmlObject): void {
	const existing = plot[key];
	plot[key] = Array.isArray(existing)
		? [...existing, node]
		: existing && typeof existing === 'object'
			? [existing, node]
			: node;
}

type ContainerBuilder = (
	chart: PptxChartData,
	family: ChartFamily,
	local: string,
	axisIds: number[],
) => XmlObject;

/** Regenerate a combination plot from each series' type and linked category/value axes. */
export function buildComboChartPlot(
	chart: PptxChartData,
	buildContainer: ContainerBuilder,
): XmlObject {
	const plot: XmlObject = { 'c:layout': {} };
	const axes = chart.axes ?? [];
	const primaryValue = axes.find((axis) => axis.axisType === 'valAx' && axis.axPos !== 'r');
	const groups = new Map<string, { tag: string; axisIds: number[]; series: PptxChartSeries[] }>();
	const placedAxes = new Map<number, { key: string; node: XmlObject }>();

	function placeAxis(
		axis: PptxChartAxisFormatting | undefined,
		id: number,
		crossId: number,
		type: 'catAx' | 'valAx',
		position: string,
	): void {
		if (placedAxes.has(id)) return;
		placedAxes.set(id, {
			key: `c:${axis?.axisType ?? type}`,
			node: buildGeneratedChartAxis(id, crossId, axis?.axPos ?? position, axis),
		});
	}

	for (const [index, series] of chart.series.entries()) {
		const { tag, family } = resolveChartContainerType(series.seriesChartType ?? 'bar');
		const value =
			series.axisId === undefined
				? primaryValue
				: (axes.find((axis) => axis.axisType === 'valAx' && axis.axisId === series.axisId) ??
					primaryValue);
		const category =
			axes.find((axis) => value?.crossAxisId !== undefined && axis.axisId === value.crossAxisId) ??
			axes.find((axis) => axis.axisType === 'catAx' || axis.axisType === 'dateAx');
		const valId = value?.axisId ?? GENERATED_CHART_AXIS_IDS.val;
		const catId = category?.axisId ?? value?.crossAxisId ?? GENERATED_CHART_AXIS_IDS.cat;
		const hasAxes = family !== 'pie' && family !== 'doughnut' && family !== 'ofPie';
		const axisIds = hasAxes ? [catId, valId] : [];
		const key = `${tag}:${axisIds.join(',')}`;
		let group = groups.get(key);
		if (!group) {
			group = { tag, axisIds, series: [] };
			groups.set(key, group);
		}
		group.series.push({ ...series, idx: series.idx ?? index });
		if (hasAxes) {
			placeAxis(category, catId, valId, 'catAx', 'b');
			placeAxis(value, valId, catId, 'valAx', 'l');
		}
	}

	for (const { tag, axisIds, series } of groups.values()) {
		const type = series[0]?.seriesChartType ?? 'bar';
		const { family } = resolveChartContainerType(type);
		const container = buildContainer(
			{ ...chart, chartType: type, series },
			family,
			tag.slice(2),
			axisIds,
		);
		addPlotNode(plot, tag, container);
	}
	for (const { key, node } of placedAxes.values()) addPlotNode(plot, key, node);
	return plot;
}
