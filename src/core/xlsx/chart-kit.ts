// The Excel chart engine: everything that reads, edits or writes a chart part, in one module the
// light ones call through `xlsxChartKit()` (`chart-engine.ts`). The painter is not part of it: the
// entries that draw charts import it (the editor's grid loads it on demand), so a program that only
// reads and saves workbooks does not carry it. A workbook without a chart never loads the engine.
// It registers itself when it is evaluated, so a bundle that imports it statically has it at once.
import { parseChartExSpace } from '../chart/ex/parse';
import { chartExSummaryFromModel } from '../chart/render/summary-from-chartex';
import { registerEngineKit } from './engine-registry';
import { chartEngineState } from './engine-state';
import { addChartEx, editChartEx } from './edit/chart-ex';
import { rewriteChartSpaceReferences } from './edit/chart-space-series';
import { chartColorPalettePatch } from './edit/chart-colors';
import {
	chartQuickLayoutPatch,
	chartStylePresetPatch,
	chartTakesQuickLayout,
	switchXlsxChartRowColumnPatch,
	toggleXlsxChartDataLabelsPatch,
} from './edit/chart-design';
import { addChart, chartSpaceOf, editChart, updateChart } from './edit/charts';
import {
	addPivotChart,
	detachPivotCharts,
	pivotChartUpdates,
	showPivotChartButtons,
} from './edit/pivot-charts';
import { parseChart } from './read/chart';
import { readChartPaletteId, readChartStylePart } from './read/chart-colors';
import { chartWithCurrentCaches } from './write/chart-cache';
import {
	writeChart,
	writeChartExSpaceOverSource,
	writeInsertedChartEx,
} from './write/drawing-chart-parts';

export const XLSX_CHART_KIT = {
	// Reading chart parts.
	parseChart,
	readChartPaletteId,
	readChartStylePart,
	parseChartExSpace,
	chartExSummaryFromModel,
	// Editing.
	addChart,
	updateChart,
	editChart,
	addChartEx,
	editChartEx,
	addPivotChart,
	showPivotChartButtons,
	pivotChartUpdates,
	detachPivotCharts,
	rewriteChartSpaceReferences,
	chartSpaceOf,
	// Chart Design.
	chartColorPalettePatch,
	chartQuickLayoutPatch,
	chartStylePresetPatch,
	chartTakesQuickLayout,
	switchXlsxChartRowColumnPatch,
	toggleXlsxChartDataLabelsPatch,
	// Writing.
	writeChart,
	writeInsertedChartEx,
	writeChartExSpaceOverSource,
	chartWithCurrentCaches,
};

export type XlsxChartKit = typeof XLSX_CHART_KIT;

registerEngineKit(chartEngineState, XLSX_CHART_KIT);
