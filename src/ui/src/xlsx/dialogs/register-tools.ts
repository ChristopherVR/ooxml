// Registers the tool dialogs: charts, paste special, page setup, zoom, sheets, protection, cell
// shifting, data tools, symbols, series and tables.
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { openCellShift, openOutlineAxis } from './cell-shift';
import { type CreateTableProps, openCreateTable } from './create-table';
import { type CustomAutoFilterProps, openCustomAutoFilter } from './custom-autofilter';
import { type Top10Props, openTop10Filter } from './top10-filter';
import { openFillSeries } from './fill-series';
import type { InsertChartProps } from './insert-chart';
import { openMoveCopySheet } from './move-copy-sheet';
import { loadDialog } from './on-demand';
import { type PageSetupProps, openPageSetup } from './page-setup';
import { openPasteSpecial, type PasteSpecialProps } from './paste-special';
import { openProtectSheet } from './protect-sheet';
import { openRemoveDuplicates } from './remove-duplicates';
import { openSymbol } from './symbol';
import { openZoom } from './zoom';
import { loadChartUiKit } from '../chart-loader';
import { connectionsPaneOpen, toggleConnectionsPane } from '../connections-pane-slot';
import { openSheetViews } from './sheet-views';
import { openPrintPreview } from './print-preview';
import type { SparklineType } from 'ooxml-core/xlsx';
import type { PivotChartFieldProps } from './pivot-field-filter';
import type { GetDataProps } from './get-data';
import type { PivotDialogMode } from './pivots';

const props = <T>(value: unknown): T =>
	value && typeof value === 'object' ? (value as T) : ({} as T);

/** The dialogs for analysing data load together, when the first of them is opened. */
const dataDialogs = (ctx: EditorContext) => loadDialog(ctx, () => import('./data-dialogs'));

export function registerToolDialogs(ctx: EditorContext): void {
	const d = ctx.dialogs;
	d.register('print-preview', (c) => openPrintPreview(c));
	const openPivot = async (c: EditorContext, mode?: PivotDialogMode) =>
		(await loadDialog(c, () => import('./pivots')))?.openPivotTable(c, mode);
	d.register('create-pivot-table', (c) => openPivot(c));
	d.register('pivot-settings', (c) => openPivot(c, { kind: 'settings' }));
	d.register('pivot-field-filter', async (c) =>
		(await loadDialog(c, () => import('./pivot-field-filter')))?.openPivotFieldFilter(c),
	);
	d.register('pivot-chart-field', async (c, p) =>
		(await loadDialog(c, () => import('./pivot-field-filter')))?.openPivotChartField(
			c,
			props<PivotChartFieldProps>(p),
		),
	);
	d.register('pivot-group', async (c) => (await dataDialogs(c))?.openPivotGroup(c));
	d.register('pivot-group-dates', async (c) => (await dataDialogs(c))?.openPivotGroupDates(c));
	d.register('pivot-field-settings', async (c, p) =>
		(await dataDialogs(c))?.openPivotFieldSettings(c, props<{ field?: string }>(p).field),
	);
	d.register('insert-slicer', async (c) => (await dataDialogs(c))?.openInsertSlicer(c));
	d.register('slicer-settings', async (c) => (await dataDialogs(c))?.openSlicerSettings(c));
	d.register('report-connections', async (c) => (await dataDialogs(c))?.openReportConnections(c));
	d.register('insert-timeline', async (c) => (await dataDialogs(c))?.openInsertTimeline(c));
	d.register('timeline-settings', async (c) => (await dataDialogs(c))?.openTimelineSettings(c));
	d.register('create-sparklines', async (c, p) =>
		(await dataDialogs(c))?.openCreateSparklines(c, props<{ type?: SparklineType }>(p).type),
	);
	d.register('sparkline-settings', async (c) => (await dataDialogs(c))?.openSparklineSettings(c));
	d.register('insert-chart', async (c, p) => {
		// The chart engine loads with the dialog: a workbook without a chart has not loaded it.
		const loaded = await loadDialog(c, () =>
			Promise.all([import('./insert-chart'), loadChartUiKit()]),
		);
		return loaded?.[0].openInsertChart(c, props<InsertChartProps>(p));
	});
	d.register('paste-special', (c, p) => openPasteSpecial(c, props<PasteSpecialProps>(p)));
	d.register('page-setup', (c, p) => openPageSetup(c, props<PageSetupProps>(p)));
	d.register('zoom', (c) => openZoom(c));
	d.register('move-copy-sheet', (c) => openMoveCopySheet(c));
	d.register('protect-sheet', (c) => openProtectSheet(c));
	d.register('insert-cells', (c) => openCellShift(c, 'insert'));
	d.register('delete-cells', (c) => openCellShift(c, 'delete'));
	d.register('group', (c) => openOutlineAxis(c, 'group'));
	d.register('ungroup', (c) => openOutlineAxis(c, 'ungroup'));
	d.register('custom-autofilter', (c, p) =>
		openCustomAutoFilter(c, props<CustomAutoFilterProps>(p)),
	);
	d.register('top10-filter', (c, p) => openTop10Filter(c, props<Top10Props>(p)));
	d.register('remove-duplicates', (c) => openRemoveDuplicates(c));
	d.register('text-to-columns', async (c) => (await dataDialogs(c))?.openTextToColumns(c));
	d.register('subtotal', async (c) => (await dataDialogs(c))?.openSubtotal(c));
	d.register('consolidate', async (c) => (await dataDialogs(c))?.openConsolidate(c));
	d.register('advanced-filter', async (c) => (await dataDialogs(c))?.openAdvancedFilter(c));
	d.register('goal-seek', async (c) => (await dataDialogs(c))?.openGoalSeek(c));
	d.register('data-table', async (c) => (await dataDialogs(c))?.openDataTable(c));
	d.register('forecast-sheet', async (c) => (await dataDialogs(c))?.openForecastSheet(c));
	d.register('scenario-manager', async (c) => (await dataDialogs(c))?.openScenarioManager(c));
	d.register('custom-views', async (c) => (await dataDialogs(c))?.openCustomViews(c));
	d.register('sheet-view', (c) => openSheetViews(c));
	d.register('edit-links', async (c) =>
		(await loadDialog(c, () => import('./edit-links')))?.openEditLinks(c),
	);
	d.register('queries-connections', async (c) => {
		if (!connectionsPaneOpen(c)) await toggleConnectionsPane(c);
		return undefined;
	});
	d.register('refresh-all', async (c) =>
		(await loadDialog(c, () => import('./refresh-all')))?.refreshAll(c),
	);
	d.register('get-data', async (c, p) =>
		(await loadDialog(c, () => import('./get-data')))?.openGetData(c, props<GetDataProps>(p)),
	);
	d.register('symbol', (c) => openSymbol(c));
	d.register('fill-series', (c) => openFillSeries(c));
	d.register('create-table', (c, p) => openCreateTable(c, props<CreateTableProps>(p)));
}
