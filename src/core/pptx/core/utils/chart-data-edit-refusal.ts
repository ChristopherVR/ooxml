/**
 * Charts whose data cannot be edited, because the edit could not be saved.
 *
 * The cells of a ChartEx chart (sunburst, treemap, waterfall...) are in a workbook. Where the deck
 * only links to that workbook, or does not hold it, an edit would leave the chart and its cells
 * apart, so the save refuses it. Every way to edit the data asks here first, so that the edit is
 * refused when it is made and the deck can still be saved.
 *
 * @module utils/chart-data-edit-refusal
 */
import type { PptxChartData, PptxChartDataEditRefusal } from '../types/chart';

/** Why the data of the chart cannot be edited, or `undefined` when it can. */
export function chartDataEditRefusal(data: PptxChartData): PptxChartDataEditRefusal | undefined {
	// Without a part the chart is new: its data is written with it.
	return data.chartPartPath ? data.dataEditRefusal : undefined;
}

/** The reasons in English, for hosts without a dictionary and for tools. */
export const CHART_DATA_EDIT_REFUSALS: Readonly<Record<PptxChartDataEditRefusal, string>> = {
	linkedWorkbook:
		'The data of this chart is in a linked workbook. Edit it there: the presentation has no copy to change.',
	missingWorkbook:
		'The data of this chart cannot be edited: the presentation does not hold the workbook it refers to.',
	unsupportedContent:
		'The data of this chart cannot be edited: the chart has content that an edit would lose.',
};

/** An edit of chart data that could not be saved. */
export class ChartDataEditRefusedError extends Error {
	constructor(readonly reason: PptxChartDataEditRefusal) {
		super(CHART_DATA_EDIT_REFUSALS[reason]);
		this.name = 'ChartDataEditRefusedError';
	}
}

/** @throws {ChartDataEditRefusedError} When the data of the chart cannot be edited. */
export function assertChartDataEditable(data: PptxChartData): void {
	const reason = chartDataEditRefusal(data);
	if (reason) throw new ChartDataEditRefusedError(reason);
}
