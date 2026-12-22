/**
 * Save-side glue between an edited chart's cache-write loop and the shared embedded-workbook
 * writer. The resolution, write-back and degrade-to-warning policy live in the format-neutral
 * chart area (`chart/workbook/package-save.ts`, shared with Word); this module resolves the
 * pptx relationship target inside the package zip being saved and adds the slide context to
 * each warning. Opt-in atomic label edits throw instead, so callers cannot publish mismatched
 * chart caches and workbook cells.
 *
 * @module chart-external-workbook-save
 */

import type JSZip from 'jszip';

import { saveChartWorkbookUpdates } from '../../../../chart/workbook/package-save';
import {
	restoreChartWorkbookCells,
	type ChartWorkbookCellChange,
} from '../../../../chart/workbook/writer';
import type { CompatibilityWarningInput } from '../../services/PptxCompatibilityService';
import type { PptxExternalData } from '../../types';
import type { PptxChartWorkbookWrite } from '../../utils/chart-xlsx-writer';
import { followWorkbookWrite, type ChartDataSheets } from '../../utils/chart-workbook-sheets';
import { partRelatesTo } from '../../utils/own-part';

/** The runtime primitives this module needs, kept explicit for testability. */
export interface ChartExternalWorkbookSaveDeps {
	zip: JSZip;
	resolveImagePath(basePath: string, target: string): string;
	reportWarning(warning: CompatibilityWarningInput): void;
	/** The session's chart data sheets, which stay its own through its writes. */
	sheets?: ChartDataSheets['allocated'];
}

/** The cells one write-back changed in an embedded workbook. */
export interface ChartWorkbookCellsWritten {
	partName: string;
	changes: readonly ChartWorkbookCellChange[];
}

/** The relationships by which a chart names its own workbook. */
export const CHART_WORKBOOK = /\/(?:package|oleObject)$/iu;

/** Whether every write landed, and the cells the writes changed, when any did. */
export interface ChartExternalWorkbookSaveResult {
	complete: boolean;
	written?: ChartWorkbookCellsWritten;
}

/**
 * Puts back the cells `written` changed wherever they still hold what it wrote, so a write-back
 * of another chart sharing the workbook, made since, stays.
 */
export async function restoreChartWorkbookWrite(
	zip: JSZip,
	written: ChartWorkbookCellsWritten,
	sheets?: ChartDataSheets['allocated'],
): Promise<void> {
	const bytes = await zip.file(written.partName)?.async('uint8array');
	const restored = bytes && (await restoreChartWorkbookCells(bytes, written.changes));
	if (!restored) return;
	followWorkbookWrite(sheets, written.partName, bytes, restored);
	zip.file(written.partName, restored);
}

/**
 * Rewrite a chart's embedded workbook to match its edited series/category/
 * name data. Atomic label edits throw on unsupported sources; other edits report warnings.
 */
export async function saveChartExternalWorkbookUpdates(
	deps: ChartExternalWorkbookSaveDeps,
	chartPartPath: string,
	slidePath: string,
	externalData: PptxExternalData | undefined,
	writes: readonly PptxChartWorkbookWrite[],
	atomic = false,
): Promise<ChartExternalWorkbookSaveResult> {
	const partName = externalData?.targetPath
		? deps.resolveImagePath(chartPartPath, externalData.targetPath)
		: undefined;
	// A workbook that is not this chart's own is left alone, like one outside the package.
	const foreign =
		partName !== undefined &&
		writes.length > 0 &&
		deps.zip.file(partName) !== null &&
		!(await partRelatesTo(deps.zip, chartPartPath, partName, CHART_WORKBOOK));
	const target = externalData && {
		...(partName !== undefined && { partName }),
		...((externalData.isExternal || foreign) && { external: true }),
	};
	let written: ChartWorkbookCellsWritten | undefined;
	const read = new Map<string, Uint8Array | undefined>();
	const complete = await saveChartWorkbookUpdates(
		{
			read: async (partName) => {
				const bytes = await deps.zip.file(partName)?.async('uint8array');
				read.set(partName, bytes);
				return bytes;
			},
			write: (partName, bytes, changes) => {
				followWorkbookWrite(deps.sheets, partName, read.get(partName), bytes);
				deps.zip.file(partName, bytes);
				written = { partName, changes };
			},
		},
		chartPartPath,
		target,
		writes,
		{
			atomic,
			report: (issue) =>
				deps.reportWarning({
					code: issue.code,
					message: issue.message,
					severity: issue.severity,
					scope: 'save',
					slideId: slidePath,
					xmlPath: issue.partName,
				}),
		},
	);
	return written ? { complete, written } : { complete };
}
