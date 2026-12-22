import type { ChartPlotGroup, ChartSpace } from '../../chart/model';
import type { ChartSpaceSeries } from '../../chart/model-series';
import { categorySource, numberSource } from '../../chart/edit/series-data';
import { NS, buildXml, children, first, parseXml } from '../../xml/index';
import { matchPivotSeries, pivotComboIndices } from '../pivot/chart-binding';
import type { PivotChartSeries } from '../pivot/chart-series';

export const COMBO_ERROR = 'This PivotChart cannot match the updated series to its plot groups.';

/** Replace data and header references without changing styling or axes. */
function updateSeries(series: ChartSpaceSeries, entry: PivotChartSeries): ChartSpaceSeries {
	const name = entry.name!;
	return {
		...series,
		tx:
			entry.nameRef && (!series.tx || series.tx.reference)
				? { text: name, reference: categorySource([name], undefined, entry.nameRef) }
				: { text: name, value: name },
		categories:
			entry.levels && entry.categoriesRef
				? {
						kind: 'multiLvlStrRef',
						formula: entry.categoriesRef,
						levels: entry.levels,
						levelPointCount: entry.categories.length,
					}
				: categorySource(entry.categories, undefined, entry.categoriesRef),
		values: numberSource(
			entry.values,
			entry.valuesRef ? series.values : undefined,
			entry.valuesRef,
		),
	};
}

/** Re-index surviving format records when the chart is reduced to one plot (`previous` holds each
 * series' old index). A new series has no prior formatting to carry over. */
function remapFormats(source: string | undefined, previous: readonly (number | undefined)[]) {
	const doc = parseXml(`<c:root xmlns:c="${NS.c}">${source ?? '<c:pivotFmts/>'}</c:root>`);
	const formats = first(doc.documentElement, 'pivotFmts', NS.c);
	if (!formats) throw new Error(COMBO_ERROR);
	const targets = new Map<number, number>();
	previous.forEach((old, target) => {
		if (old !== undefined) targets.set(old, target);
	});
	const records = new Map<number, string>();
	for (const record of children(formats, 'pivotFmt', NS.c)) {
		const idx = first(record, 'idx', NS.c);
		if (!idx?.hasAttribute('val')) continue;
		const target = targets.get(Number(idx.getAttribute('val')));
		if (target === undefined) continue;
		idx.setAttribute('val', String(target));
		records.set(target, buildXml(record));
	}
	return `<c:pivotFmts>${previous.map((_, i) => records.get(i) ?? `<c:pivotFmt><c:idx val="${i}"/></c:pivotFmt>`).join('')}</c:pivotFmts>`;
}

/** Excel 16 resets the chart to its first serialized plot type when the
 * number of series changes. Remove axes used only by discarded plots. */
function resetPlots(
	space: ChartSpace,
	data: PivotChartSeries[],
	matched: readonly (number | undefined)[],
): ChartSpace {
	const group = space.plotArea.groups[0]!;
	const series = data.map((entry, index) => {
		const old = matched[index];
		const previous =
			old === undefined ? undefined : group.series.find((item) => item.index === old);
		return updateSeries({ dataPoints: [], ...previous, index, order: index }, entry);
	});
	const axes = space.plotArea.axes.filter(
		(axis) => axis.id !== undefined && group.axisIds.includes(axis.id),
	);
	return {
		...space,
		pivotFormatsXml: remapFormats(space.pivotFormatsXml, matched),
		plotArea: { ...space.plotArea, groups: [{ ...group, series }], axes },
	};
}

/** Plot order can differ from report column order. Match stable names first,
 * then pair the remaining renamed columns by their original global indices. */
export function refreshPivotPlots(space: ChartSpace, data: PivotChartSeries[]): ChartSpace {
	const indices = pivotComboIndices(space);
	if (!indices || !data.length || data.some((entry) => !entry.name?.trim()))
		throw new Error(COMBO_ERROR);
	const matched = matchPivotSeries(
		indices,
		data.map((entry) => entry.name),
	);
	const known = [...indices.values()].flat();
	if (known.length !== data.length) {
		// Series without a caption cannot be matched by one: they take the report columns left over,
		// in index order.
		const unnamed = [...(indices.get('') ?? [])];
		const paired = matched.map((index) => index ?? unnamed.shift());
		return resetPlots(space, data, paired);
	}
	const renamed: PivotChartSeries[] = [];
	const byIndex = new Map<number, PivotChartSeries>();
	for (const [at, entry] of data.entries()) {
		const index = matched[at];
		if (index === undefined) renamed.push(entry);
		else byIndex.set(index, entry);
	}
	const free = known.filter((i) => !byIndex.has(i)).sort((a, b) => a - b);
	renamed.forEach((entry, i) => byIndex.set(free[i]!, entry));
	const groups: ChartPlotGroup[] = space.plotArea.groups.map((group) => ({
		...group,
		series: group.series.map((series) => updateSeries(series, byIndex.get(series.index!)!)),
	}));
	return { ...space, plotArea: { ...space.plotArea, groups } };
}
