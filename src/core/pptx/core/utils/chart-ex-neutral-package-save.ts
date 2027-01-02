// Save a supported ChartEx edit and its embedded workbook as one package update.
import type JSZip from 'jszip';
import {
	appendChartExWorkbookData,
	chartExDataChanged,
	chartExSpaceWorkbookWrites,
	parseChartExSpace,
	writeChartExSpaceOverSource,
	writeChartWorkbookUpdates,
	type ChartWorkbookWrite,
} from '../../../chart';
import { chartExEditsAsLiterals } from '../../../chart/ex/literal-data';
import type { PptxChartData } from '../types';
import { ChartDataEditRefusedError } from './chart-data-edit-refusal';
import { planChartExNeutralSave } from './chart-ex-neutral-save';
import { chartExWorkbookPart } from './chart-ex-workbook-part';
import { followWorkbookWrite, placeChartData, type ChartDataSheets } from './chart-workbook-sheets';
/** A refused ChartEx save must reach the host instead of silently exporting the old chart. */
export class ChartExSaveRefusedError extends Error {
	constructor(
		readonly reason: string,
		/** The chart as the reader knows it, and its part. */
		readonly chart: string,
		readonly partPath: string,
	) {
		super(
			`${chart} cannot be saved as edited. ${reason} Undo the last edits of it, then save again.`,
		);
		this.name = 'ChartExSaveRefusedError';
	}
}
/** `The sunburst chart "Sales"`, as a message names a chart. */
function chartName({ title, chartType }: PptxChartData): string {
	const text = title?.replace(/\s+/gu, ' ').trim();
	return `The ${chartType} chart${text ? ` "${text.slice(0, 80)}"` : ' without a title'}`;
}
/** Undefined means the view edit is not claimed. Claimed data failures throw before either part changes. */
export async function saveChartExPackageThroughNeutral(
	zip: JSZip,
	part: string,
	xml: string,
	before: PptxChartData,
	after: PptxChartData,
	sheets: ChartDataSheets,
): Promise<string | undefined> {
	try {
		return await saveChartExPackage(zip, part, xml, before, after, sheets);
	} catch (error) {
		const reason = error instanceof Error ? error.message : String(error);
		throw new ChartExSaveRefusedError(reason, chartName(before), part);
	}
}
async function saveChartExPackage(
	zip: JSZip,
	part: string,
	xml: string,
	before: PptxChartData,
	after: PptxChartData,
	sheets: ChartDataSheets,
): Promise<string | undefined> {
	const edits = planChartExNeutralSave(before, after);
	if (!edits) return undefined;
	if (!edits.length) return xml;
	const parsed = parseChartExSpace(xml);
	if (parsed.issues.length) throw new Error('The ChartEx source contains unsupported content.');
	const original = parsed.chartExSpace;
	let space = original;
	for (const edit of edits) space = edit(space);
	let workbook: { part: string; bytes: Uint8Array; written?: () => void } | undefined;
	if (chartExDataChanged(original, space)) {
		const relId = original.chartData.externalData?.relId;
		if (relId) {
			const source = await chartExWorkbookPart(zip, part, relId);
			if ('refusal' in source) throw new ChartDataEditRefusedError(source.refusal);
			const target = source.part;
			const bytes = await zip.file(target)!.async('uint8array');

			let prior: ChartWorkbookWrite[] | undefined, next: ChartWorkbookWrite[] | undefined;
			try {
				prior = chartExSpaceWorkbookWrites(original);
				next = chartExSpaceWorkbookWrites(space);
			} catch {
				/* Structural dimensions need a fresh sheet. */
			}
			const vectors = (writes: readonly ChartWorkbookWrite[]) =>
				writes.map((write) => [write.formula, write.isNumeric, write.cellCount]);
			if (
				prior &&
				next &&
				original.chartData.data.length === space.chartData.data.length &&
				original.plotArea.series.length === space.plotArea.series.length &&
				JSON.stringify(vectors(prior)) === JSON.stringify(vectors(next))
			) {
				await writeChartWorkbookUpdates(bytes, prior, { atomic: true, requireCurrentValues: true });
				const updated = await writeChartWorkbookUpdates(
					bytes,
					chartExSpaceWorkbookWrites(space, undefined, original),
					{ atomic: true },
				);
				const after = updated.bytes ?? bytes;
				workbook = {
					part: target,
					bytes: after,
					written: () => followWorkbookWrite(sheets.allocated, target, bytes, after),
				};
			} else {
				const place = await placeChartData(zip, target, part, sheets);
				const rebased = await appendChartExWorkbookData(bytes, original, space, place.options);
				space = rebased.space;
				workbook = {
					part: target,
					bytes: rebased.bytes,
					written: () => place.written(rebased.sheetName, rebased.bytes),
				};
			}
		} else {
			// Without a workbook there are no cells to follow: a changed cell reference becomes its data.
			space = chartExEditsAsLiterals(original, space);
		}
	}
	const result = writeChartExSpaceOverSource(xml, space);
	if (workbook) {
		zip.file(workbook.part, workbook.bytes);
		workbook.written?.();
	}
	return result;
}
