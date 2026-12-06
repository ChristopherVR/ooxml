// Charts in the editor: what Insert Chart and Change Chart Type offer, and the edits Chart Design
// makes to the selected chart. The chart model and its operations are the shared core's
// (`ooxml-core/chart`, `ooxml-core/docx`); this module maps picker choices onto them and
// dispatches the result as one undo step (`replaceSelectedChart`).
import type { EditorView } from 'prosemirror-view';
import {
	CHART_EX_FAMILIES,
	setChartDataLabels,
	setChartExLegend,
	setChartLegend,
	setChartTitleVisible,
	setChartType,
	switchChartRowColumn,
	type ChartExFamily,
	type ChartTypeTarget,
} from 'ooxml-core/chart';
import {
	applyDocxChartDesign,
	editDocxChartEx,
	editDocxChart,
	type DocxChart,
} from 'ooxml-core/docx';
import { replaceSelectedChart, selectedChart } from 'ooxml-core/docx/ui';
import { chartDesignPick, type ChartDesignGalleryKind } from './chart-design-galleries';
import type { LocalizationKey } from './localization';
import type { RibbonAction } from './ribbon-action';

/** The chart types the picker offers, with their label keys, in Word's gallery order. */
export const DOCX_CHART_TYPES: ReadonlyArray<readonly [id: string, label: LocalizationKey]> = [
	['column', 'chart.type.column'],
	['bar', 'chart.type.bar'],
	['line', 'chart.type.line'],
	['area', 'chart.type.area'],
	['pie', 'chart.type.pie'],
	['doughnut', 'chart.type.doughnut'],
	['scatter', 'chart.type.scatter'],
	['radar', 'chart.type.radar'],
];

/** The extended chart families, after the classic types as in Word's gallery; ids are `cx:<family>`. */
export const DOCX_CHART_EX_TYPES: ReadonlyArray<readonly [id: string, label: LocalizationKey]> =
	CHART_EX_FAMILIES.map(
		(family) =>
			[
				`cx:${family}`,
				`chart.type.${family === 'clusteredColumn' ? 'histogram' : family}` as LocalizationKey,
			] as const,
	);

/** The extended chart family a picker id names, or undefined for a classic type. */
export function chartExPickerFamily(type: string): ChartExFamily | undefined {
	const family = type.startsWith('cx:') ? type.slice(3) : '';
	return (CHART_EX_FAMILIES as readonly string[]).includes(family)
		? (family as ChartExFamily)
		: undefined;
}

export const DOCX_CHART_GROUPINGS: ReadonlyArray<readonly [id: string, label: LocalizationKey]> = [
	['clustered', 'Clustered'],
	['stacked', 'Stacked'],
	['percentStacked', '100% Stacked'],
];

/** Types whose grouping the picker offers. */
export const DOCX_GROUPED_CHART_TYPES = ['column', 'bar'];

/** The type switch a picker choice asks for. */
export function chartTypeTarget(type: string, grouping: string): ChartTypeTarget {
	const bars = type === 'column' || type === 'bar';
	if (bars)
		return {
			kind: 'bar',
			barDirection: type === 'bar' ? 'bar' : 'col',
			grouping: grouping === 'stacked' || grouping === 'percentStacked' ? grouping : 'clustered',
		};
	const kind = DOCX_CHART_TYPES.some(([id]) => id === type) ? type : 'bar';
	return { kind: kind as ChartTypeTarget['kind'] };
}

/** The picker choice that describes `chart` (Change Chart Type opens on it). */
export function chartPickerChoice(chart: DocxChart): { type: string; grouping: string } {
	const group = chart.chartSpace?.plotArea.groups[0];
	const kind = group?.kind ?? 'bar';
	const type = kind === 'bar' ? (group?.barDirection === 'bar' ? 'bar' : 'column') : String(kind);
	const grouping =
		group?.grouping === 'stacked' || group?.grouping === 'percentStacked'
			? group.grouping
			: 'clustered';
	return { type, grouping };
}

/** Applies `edit` to the selected chart; false when no editable chart is selected. */
export function editSelectedChart(
	view: EditorView,
	edit: (chart: DocxChart) => DocxChart,
): boolean {
	const selected = selectedChart(view.state);
	if (!view.editable || !selected?.editable) return false;
	const next = edit(selected.chart);
	if (next === selected.chart) return true;
	const tr = replaceSelectedChart(view.state, next);
	if (!tr) return false;
	view.dispatch(tr);
	return true;
}

/** Change Chart Type for the selected chart. */
export function setSelectedChartType(view: EditorView, type: string, grouping: string): boolean {
	return editSelectedChart(view, (chart) =>
		editDocxChart(chart, (space) => setChartType(space, chartTypeTarget(type, grouping))),
	);
}

/** Chart Design > Legend: `none`, or a position (`r`, `t`, `l`, `b`). */
export function setSelectedChartLegend(view: EditorView, value: string): boolean {
	return editSelectedChart(view, (chart) =>
		chart.chartExSpace
			? editDocxChartEx(chart, (space) =>
					setChartExLegend(space, { visible: value !== 'none', position: value }),
				)
			: editDocxChart(chart, (space) =>
					value === 'none'
						? setChartLegend(space, { visible: false })
						: setChartLegend(space, { position: value as 'r' | 't' | 'l' | 'b' }),
				),
	);
}

/** Chart Design > Switch Row/Column: transposes categories and series on the selected chart. */
export function switchSelectedChartRowColumn(view: EditorView): boolean {
	return editSelectedChart(view, (chart) =>
		editDocxChart(chart, (space) => switchChartRowColumn(space)),
	);
}

/** Chart Design > Add Chart Element: toggles chart title, legend, or data labels. */
export function toggleSelectedChartElement(view: EditorView, element: string): boolean {
	return editSelectedChart(view, (chart) =>
		editDocxChart(chart, (space) => {
			if (element === 'title') {
				const visible = !space.autoTitleDeleted && Boolean(space.title);
				return setChartTitleVisible(space, !visible);
			}
			if (element === 'legend') {
				return setChartLegend(space, space.legend ? { visible: false } : { position: 'r' });
			}
			if (element === 'dataLabels') {
				const hasLabels = space.plotArea.groups.some(
					(g) => g.dataLabels?.showValue || g.series.some((s) => s.dataLabels?.showValue),
				);
				return setChartDataLabels(
					space,
					hasLabels ? { show: false } : { show: true, showValue: true },
				);
			}
			return space;
		}),
	);
}

/** Chart Design > Chart Styles, Change Colors or Quick Layout: the picked item, on the selected chart. */
export function applySelectedChartDesign(
	view: EditorView,
	gallery: ChartDesignGalleryKind,
	item: string,
): boolean {
	const pick = chartDesignPick(gallery, item);
	return pick ? editSelectedChart(view, (chart) => applyDocxChartDesign(chart, pick)) : false;
}

/** A Chart Design action (legend, chart element, switch row/column) on the selected chart. */
export function runChartAction(
	view: EditorView,
	action: Extract<RibbonAction, { type: 'chart' }>,
): void {
	if (action.key === 'legend') setSelectedChartLegend(view, action.value);
	else if (action.key === 'addElement') toggleSelectedChartElement(view, action.value);
	else if (action.key === 'switchRowColumn') switchSelectedChartRowColumn(view);
	else if (action.key === 'design') applySelectedChartDesign(view, action.gallery, action.item);
}
