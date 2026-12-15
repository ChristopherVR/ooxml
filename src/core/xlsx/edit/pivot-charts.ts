import type { ChartSpace, ChartPlotGroup } from '../../chart/model';
import { categorySource, numberSource } from '../../chart/edit/series-data';
import type { ChartSpaceSeries } from '../../chart/model-series';
import type { DrawingAnchor, ChartObject, PivotTable, Workbook } from '../model';
import { pivotGrid, type PivotGrid } from '../pivot/aggregate';
import {
	chartSpaceWithPivotButtons,
	chartUsesPivot,
	pivotChartButtons,
	pivotComboIndices,
	type PivotChartButton,
	withoutPivotChartButtons,
} from '../pivot/chart-binding';
import { pivotChartSeries } from '../pivot/chart-series';
import { chartObjectFromSpace } from '../read/chart';
import { chartSpaceFromObject } from '../write/chart-space';
import { addChart } from './charts';
import { sheetAt, sheetDrawingAt, type EditContext } from './context';

function pivotFormats(series: readonly ChartSpaceSeries[]): string {
	return `<c:pivotFmts>${series.map(({ index }) => `<c:pivotFmt><c:idx val="${index}"/></c:pivotFmt>`).join('')}</c:pivotFmts>`;
}

function withNewData(group: ChartPlotGroup, series: ChartSpaceSeries[], old: ChartObject) {
	return series.map((entry, index) => {
		const named = old.series.findIndex((s) => s.name === entry.tx?.value);
		const format = group.series[named < 0 ? index : named];
		const { tx, categories, values, xValues, yValues } = entry;
		const next: ChartSpaceSeries = { ...entry, ...format, index, order: index };
		for (const [key, value] of Object.entries({ tx, categories, values, xValues, yValues })) {
			if (value === undefined) Reflect.deleteProperty(next, key);
			else Reflect.set(next, key, value);
		}
		return next;
	});
}

export function addPivotChart(
	ctx: EditContext,
	sheet: number,
	pivotSheet: number,
	name: string,
	anchor: DrawingAnchor,
): number {
	const ws = sheetAt(ctx.workbook, pivotSheet);
	const pivot = ws.pivotTables?.find((entry) => entry.name === name);
	if (!pivot) throw new Error('The selected PivotTable is not available.');
	const formats = new Set<number>();
	for (const host of ctx.workbook.sheets)
		for (const drawing of host.drawings)
			if (
				drawing.kind === 'chart' &&
				drawing.chartSpace?.pivotSource &&
				chartUsesPivot(drawing, ws.name, name)
			)
				formats.add(drawing.chartSpace.pivotSource.formatId);
	let formatId = 0;
	while (formats.has(formatId)) formatId++;
	const frame: ChartObject = {
		kind: 'chart',
		anchor,
		chartType: 'column',
		showLegend: !!pivot.columnField || !!pivot.additionalValues?.length || !!pivot.calculatedField,
		series: pivotChartSeries(pivot, pivotGrid(pivot), ws.name),
	};
	const space = chartSpaceFromObject(frame);
	space.pivotSource = { name: `[Book.xlsx]${ws.name}!${pivot.name}`, formatId };
	space.pivotFormatsXml = pivotFormats(space.plotArea.groups[0]?.series ?? []);
	return addChart(ctx, sheet, { ...frame, chartSpace: chartSpaceWithPivotButtons(space, true) });
}

const COMBO_ERROR = 'This PivotChart cannot match the updated series to its plot groups.';

/** A new or missing series needs a decision about which plot owns it. Refuse
 * the whole edit before it touches the report, even when other charts fit. */
function refreshCombo(space: ChartSpace, data: ChartObject['series']): ChartPlotGroup[] {
	const indices = pivotComboIndices(space);
	if (!indices || indices.size !== data.length) throw new Error(COMBO_ERROR);
	const byIndex = new Map<number, ChartObject['series'][number]>();
	for (const entry of data) {
		const index = entry.name && indices.get(entry.name);
		if (typeof index !== 'number' || byIndex.has(index)) throw new Error(COMBO_ERROR);
		byIndex.set(index, entry);
	}
	return space.plotArea.groups.map((group) => ({
		...group,
		series: group.series.map((series) => {
			const entry = byIndex.get(series.index!)!;
			const next = {
				...series,
				categories: categorySource(entry.categories, undefined, entry.categoriesRef),
				values: numberSource(
					entry.values,
					entry.valuesRef ? series.values : undefined,
					entry.valuesRef,
				),
			};
			if (series.tx?.reference && entry.name && entry.nameRef)
				next.tx = {
					text: entry.name,
					reference: categorySource([entry.name], undefined, entry.nameRef),
				};
			return next;
		}),
	}));
}

/** Computes updates before the pivot and its drawings enter the same undo step. */
export function pivotChartUpdates(
	workbook: Workbook,
	sheetName: string,
	pivot: PivotTable,
	grid: PivotGrid,
	previousName = pivot.name,
): Map<number, Map<ChartObject, ChartObject>> {
	const updates = new Map<number, Map<ChartObject, ChartObject>>();
	let data: ChartObject['series'] | undefined;
	let comboData: ChartObject['series'] | undefined;
	workbook.sheets.forEach((sheet, index) => {
		for (const drawing of sheet.drawings) {
			if (drawing.kind !== 'chart' || !chartUsesPivot(drawing, sheetName, previousName)) continue;
			const space = drawing.chartSpace;
			const group = space?.plotArea.groups[0];
			if (!space || !group) continue;
			const combo = space.plotArea.groups.length > 1;
			if (drawing.editBlocked) {
				if (combo || previousName !== pivot.name) throw new Error(drawing.editBlocked);
				continue;
			}
			let groups: ChartPlotGroup[];
			if (combo) {
				comboData ??= pivotChartSeries(pivot, grid, sheetName, true);
				groups = refreshCombo(space, comboData);
			} else {
				data ??= pivotChartSeries(pivot, grid, sheetName);
				const fresh =
					chartSpaceFromObject({ ...drawing, series: data }).plotArea.groups[0]?.series ?? [];
				groups = [{ ...group, series: withNewData(group, fresh, drawing) }];
			}
			let next: ChartSpace = {
				...space,
				...(space.pivotSource && previousName !== pivot.name
					? {
							pivotSource: {
								...space.pivotSource,
								name:
									space.pivotSource.name.slice(0, space.pivotSource.name.lastIndexOf('!') + 1) +
									pivot.name,
							},
						}
					: {}),
				plotArea: { ...space.plotArea, groups },
			};
			if ((!combo && groups[0]!.series.length !== group.series.length) || !space.pivotFormatsXml)
				next = { ...next, pivotFormatsXml: pivotFormats(groups.flatMap((plot) => plot.series)) };
			let entries = updates.get(index);
			if (!entries) updates.set(index, (entries = new Map()));
			entries.set(drawing, chartObjectFromSpace(next, drawing));
		}
	});
	return updates;
}

export function showPivotChartButtons(
	ctx: EditContext,
	sheet: number,
	index: number,
	visible: boolean,
	role?: PivotChartButton,
): void {
	const drawing = sheetDrawingAt(ctx.workbook, sheet, index);
	if (drawing?.kind !== 'chart' || !drawing.chartSpace?.pivotSource || drawing.editBlocked)
		throw new Error('The selected PivotTable is not available.');
	const roles = new Set(pivotChartButtons(drawing));
	if (role !== undefined) {
		if (roles.has(role) === visible) return;
		if (visible) roles.add(role);
		else roles.delete(role);
	}
	const next = chartObjectFromSpace(
		chartSpaceWithPivotButtons(drawing.chartSpace, role === undefined ? visible : roles),
		drawing,
	);
	ctx.run(
		'Field Buttons',
		'annotations',
		[{ kind: 'parts', sheet, parts: ['drawings'] }],
		() => {
			const ws = sheetAt(ctx.workbook, sheet);
			ws.drawings = ws.drawings.map((entry) => (entry === drawing ? next : entry));
		},
		{ sheet },
	);
}

function detachCombo(space: ChartSpace): void {
	if (!pivotComboIndices(space)) throw new Error(COMBO_ERROR);
	for (const plot of space.plotArea.groups) {
		for (const series of plot.series) {
			if (series.tx?.reference) {
				const value = series.tx.text ?? series.tx.value!;
				series.tx = { value, text: value };
			}
			for (const source of [series.categories, series.values]) {
				if (!source?.formula) continue;
				if (!source.cache) throw new Error(COMBO_ERROR);
				delete source.formula;
				source.kind = source.cache.type === 'number' ? 'numLit' : 'strLit';
			}
		}
	}
}

/** Excel leaves a regular chart with cached data when its report is deleted. */
export function detachPivotCharts(
	workbook: Workbook,
	sheetName: string,
	pivotName: string,
	removedSheet?: number,
) {
	const updates = new Map<number, Map<ChartObject, ChartObject>>();
	workbook.sheets.forEach((sheet, index) => {
		if (index === removedSheet) return;
		for (const chart of sheet.drawings) {
			if (
				chart.kind !== 'chart' ||
				!chart.chartSpace ||
				!chartUsesPivot(chart, sheetName, pivotName)
			)
				continue;
			if (chart.editBlocked) throw new Error(chart.editBlocked);
			const next = structuredClone(chart.chartSpace);
			delete next.pivotSource;
			delete next.pivotFormatsXml;
			withoutPivotChartButtons(next);
			const group = next.plotArea.groups[0];
			if (group && next.plotArea.groups.length === 1) {
				const data = chart.series.map(
					({ nameRef: _name, categoriesRef: _category, valuesRef: _value, ...series }) => series,
				);
				const literal = chartSpaceFromObject({ ...chart, series: data });
				group.series = withNewData(group, literal.plotArea.groups[0]?.series ?? [], chart);
			} else if (group) detachCombo(next);
			let entries = updates.get(index);
			if (!entries) updates.set(index, (entries = new Map()));
			entries.set(chart, chartObjectFromSpace(next, chart));
		}
	});
	return updates;
}

export { applyPivotChartUpdates } from './pivot-chart-updates';
