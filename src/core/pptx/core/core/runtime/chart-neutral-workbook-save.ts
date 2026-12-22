// Package adapter for a classic chart's structural data edit; core owns allocation and references.
import type JSZip from 'jszip';
import {
	appendChartWorkbookSheet,
	chartIssuesLostOnWrite,
	chartSeriesEntries,
	chartSpaceRangeConflicts,
	needsChartDataSheet,
	openEmbeddedPackage,
	rebaseChartData,
	worksheetPathsByName,
	type ChartSpace,
} from '../../../../chart';
import { readChartSpaceSource, writeParsedChartSpace } from '../../../../chart/keep-source';
import { chartSpaceWorkbookWrites } from '../../../../chart/workbook/space-writes';
import { parseChartFormulaRange } from '../../../../chart/workbook/cellref';
import { chartRangeOnlyCells, chartWorkbookHolds } from '../../../../chart/workbook/holds';
import type { ChartWorkbookWrite } from '../../../../chart/workbook/writer';
import type { PptxChartData, XmlObject } from '../../types';
import type { NeutralChartSave } from '../../utils/chart-neutral-save';
import { partRelatesTo } from '../../utils/own-part';
import { CHART_WORKBOOK } from './chart-external-workbook-save';
import {
	chartPartSheets,
	ownChartDataSheets,
	placeChartData,
	type ChartDataSheets,
} from '../../utils/chart-workbook-sheets';

type ResolvePath = (base: string, target: string) => string;
export type ReadChartSource = typeof readChartSpaceSource;
export interface ChartRefreshSource {
	readSource: ReadChartSource;
	readTree?: () => XmlObject;
}

/** A chart save can see the same source as the edit baseline and again at workbook write-back. */
export function chartSourcesForSave(): ReadChartSource {
	const sources = new Map<string, ReturnType<ReadChartSource>>();
	return (text) => {
		const previous = sources.get(text);
		if (previous) return previous;
		const source = readChartSpaceSource(text);
		sources.set(text, source);
		return source;
	};
}

const seriesOf = (space: ChartSpace) => space.plotArea.groups.flatMap((group) => group.series);

/** The ranges a series reads its points from. */
const seriesRanges = (series: ChartSpace['plotArea']['groups'][number]['series'][number]) =>
	[series.values, series.yValues, series.categories, series.xValues].flatMap((source) =>
		source?.formula ? [source.formula] : [],
	);

const escapeXml = (text: string) =>
	text.replace(/&/gu, '&amp;').replace(/</gu, '&lt;').replace(/'/gu, '&apos;');

/**
 * Whether the part `xml` (read as `after`) lost a series of `before` together with its ranges. A
 * series the chart hides keeps its ranges in its filtered-series extension and its cells stay
 * where they are, so the other series keep theirs.
 */
function dropsSeries(after: ChartSpace, xml: string, before: ChartSpace): boolean {
	if (seriesOf(after).length >= seriesOf(before).length) return false;
	const kept = new Set(seriesOf(after).flatMap(seriesRanges));
	return seriesOf(before).some((series) =>
		seriesRanges(series).some(
			(range) => !kept.has(range) && !xml.includes(range) && !xml.includes(escapeXml(range)),
		),
	);
}

/**
 * The workbook writes that bring the cells the part `before` read in line with the part `after`
 * (`chartSpaceWorkbookWrites`). A series hidden rather than removed is no structural change.
 */
export function workbookWritesForChart(
	readSource: ReadChartSource,
	before: string,
	after: string,
): ChartWorkbookWrite[] {
	try {
		const space = readSource(after).chartSpace;
		const prior = readSource(before).chartSpace;
		const writes = chartSpaceWorkbookWrites(space, prior);
		return dropsSeries(space, after, prior)
			? writes
			: writes.map(({ seriesCount: _count, ...write }) => write);
	} catch {
		return [];
	}
}

/**
 * `writes` as the embedded workbook still needs them. A write the workbook already holds is left
 * out: every point the cache lists is in its cell, and for a range the chart did not read before
 * every other cell of it is empty (`chartWorkbookHolds`). Such a write changes nothing, so it needs
 * neither a cell written nor a sheet of its own: a state undo brings back still reads the cells it
 * was saved over. A range of a chart data sheet the session allocated (`allocated`) holds only the
 * session's data, so one the chart did not read before is written where it is, its other cells
 * emptied. Removed rows and a series removed from ranges the chart keeps reading always need a
 * sheet of their own (`needsChartDataSheet`). Any write that cannot be checked is kept.
 */
export async function pendingWorkbookWrites(
	zip: JSZip,
	chart: PptxChartData,
	resolve: ResolvePath,
	writes: readonly ChartWorkbookWrite[],
	allocated?: ChartDataSheets['allocated'],
): Promise<ChartWorkbookWrite[]> {
	const target = chart.externalData;
	if (!writes.length || !target?.targetPath || target.isExternal || !chart.chartPartPath)
		return [...writes];
	try {
		const path = resolve(chart.chartPartPath, target.targetPath);
		const bytes = await zip.file(path)?.async('uint8array');
		if (!bytes) return [...writes];
		const workbook = await openEmbeddedPackage(bytes);
		const paths = await worksheetPathsByName(workbook);
		const own = new Set(await ownChartDataSheets(zip, path, allocated));
		const pending: ChartWorkbookWrite[] = [];
		for (const write of writes) {
			// In ranges the chart keeps reading, removed rows move every cell below them, and a
			// removed series leaves the others where a fresh sheet would not put them: the listed
			// cells show neither. A range it did not read before lists every point it holds.
			if (!write.only && (write.removedRows?.length || write.seriesCount !== undefined)) {
				pending.push(write);
				continue;
			}
			if (await chartWorkbookHolds(workbook, paths, write)) continue;
			const sheet = parseChartFormulaRange(write.formula)?.sheetName.toLowerCase();
			const cells =
				write.only && !write.resized && sheet !== undefined && own.has(sheet)
					? await chartRangeOnlyCells(workbook, paths, write)
					: undefined;
			if (cells) {
				const {
					only: _only,
					seriesCount: _count,
					removedRows: _rows,
					totalRowsBefore: _total,
					...plain
				} = write;
				pending.push({ ...plain, cells });
			} else pending.push(write);
		}
		return pending;
	} catch {
		return [...writes];
	}
}

/**
 * Stage both parts before changing the package. Unsupported workbook sources fail atomically.
 * The data goes on a sheet of its own (`placeChartData`).
 */
async function prepareWorkbook(
	zip: JSZip,
	chart: PptxChartData,
	saved: NeutralChartSave,
	resolve: ResolvePath,
	sheets: ChartDataSheets,
	readSource: ReadChartSource = readChartSpaceSource,
): Promise<NeutralChartSave> {
	if (!saved.workbookModel) return saved;
	const indexes =
		saved.seriesIndexes ??
		chartSeriesEntries(saved.workbookModel).map(({ series }) => series.index);
	const syncIds = () =>
		indexes.forEach((id, index) => {
			const target = chart.series[index];
			if (target && id !== undefined) target.idx = id;
		});
	if (!chart.externalData) {
		syncIds();
		return saved;
	}
	const data = chart.externalData;
	if (data.isExternal || !data.targetPath || !chart.chartPartPath)
		throw new Error('Structural chart edits require an accessible embedded workbook.');
	const path = resolve(chart.chartPartPath, data.targetPath);
	const own = await partRelatesTo(zip, chart.chartPartPath, path, CHART_WORKBOOK);
	const bytes = own ? await zip.file(path)?.async('uint8array') : undefined;
	if (!bytes) throw new Error('The embedded chart workbook is missing.');
	const place = await placeChartData(zip, path, chart.chartPartPath, sheets);
	let model: ChartSpace | undefined;
	const written = await appendChartWorkbookSheet(
		bytes,
		(name) => {
			const rebased = rebaseChartData(saved.workbookModel!, name);
			model = rebased.chartSpace;
			return rebased.rows;
		},
		place.options,
	);
	const xml = writeParsedChartSpace(readSource(saved.xml), model!);
	zip.file(path, written.bytes);
	place.written(written.sheetName, written.bytes);
	syncIds();
	return { xml, workbookRebased: true };
}

export class NeutralChartSaveRefusedError extends Error {}

export async function prepareNeutralChartWorkbook(
	...args: Parameters<typeof prepareWorkbook>
): Promise<NeutralChartSave> {
	try {
		return await prepareWorkbook(...args);
	} catch (error) {
		throw new NeutralChartSaveRefusedError(error instanceof Error ? error.message : String(error));
	}
}

/**
 * Whether `xml` names a sheet its embedded workbook lacks that `inStep`, the part the workbook is
 * in step with, does not: a sheet this session removed. A sheet the part named as loaded stays the
 * cell-for-cell write-back's to report.
 */
async function namesRemovedSheet(
	zip: JSZip,
	chart: PptxChartData,
	xml: string,
	inStep: string | undefined,
	resolve: ResolvePath,
): Promise<boolean> {
	const target = chart.externalData?.targetPath;
	if (!target || !chart.chartPartPath) return false;
	const bytes = await zip.file(resolve(chart.chartPartPath, target))?.async('uint8array');
	if (!bytes) return false;
	const sheets = await worksheetPathsByName(await openEmbeddedPackage(bytes));
	const named = chartPartSheets(inStep ?? '');
	return [...chartPartSheets(xml)].some((sheet) => !sheets.has(sheet) && !named.has(sheet));
}

/**
 * Whether `after` has a series whose values have no range that none of `before` had, beside series that read
 * cells: the data sheet had no free column for it next to the last one.
 */
function addsSeriesWithoutCells(after: ChartSpace, before: readonly ChartSpace[]): boolean {
	const all = seriesOf(after);
	const known = new Set(before.flatMap(seriesOf).map(({ index }) => index));
	const hasCells = (series: (typeof all)[number]) =>
		(series.values ?? series.yValues)?.formula !== undefined;
	return all.some(hasCells) && all.some((item) => !known.has(item.index) && !hasCells(item));
}

/**
 * `xml`, a chart part about to be saved, with its data moved onto a sheet of its own in its
 * embedded workbook when its ranges cannot hold its caches where those of `from` (the part the save
 * started from) and `inStep` (the one the workbook is in step with) could
 * (`chartSpaceRangeConflicts`), when its rows, series or range extents changed
 * (`needsChartDataSheet`), when it adds a series that has no cells, or when it names a sheet this
 * session removed: a writer that changed the
 * rows or series without new ranges, or data saved over a part it was not edited from, or a state
 * undo brought back after its sheet was removed. `undefined` when the ranges hold the caches, or
 * when the part has no embedded workbook or cannot be written by the shared writer; the
 * cell-for-cell write-back then reports what it cannot write.
 */
export async function rebaseConflictingChartRanges(
	zip: JSZip,
	chart: PptxChartData,
	xml: string,
	from: string,
	inStep: string | undefined,
	resolve: ResolvePath,
	sheets: ChartDataSheets,
	readSource: ReadChartSource,
): Promise<string | undefined> {
	if (!chart.externalData || chart.externalData.isExternal) return undefined;
	try {
		const { chartSpace, issues } = readSource(xml);
		if (chartIssuesLostOnWrite(issues).length > 0) return undefined;
		const before = [from, inStep].flatMap((part) =>
			part === undefined ? [] : [readSource(part).chartSpace],
		);
		const writes = await pendingWorkbookWrites(
			zip,
			chart,
			resolve,
			workbookWritesForChart(readSource, inStep ?? from, xml),
			sheets.allocated,
		);
		// Data whose rows, series or range extents changed against the part it was edited from moves
		// to a fresh sheet whichever part the workbook is in step with, so saving it again, after an
		// undo or a redo, gives the same part.
		const edited = workbookWritesForChart(readSource, from, xml).some(
			(write) =>
				write.removedRows?.length ||
				write.resized ||
				(write.seriesCount !== undefined && !write.only),
		);
		if (
			!edited &&
			chartSpaceRangeConflicts(chartSpace, ...before).length === 0 &&
			!addsSeriesWithoutCells(chartSpace, before) &&
			!needsChartDataSheet(writes) &&
			!(await namesRemovedSheet(zip, chart, xml, inStep, resolve))
		)
			return undefined;
		return (
			await prepareWorkbook(
				zip,
				chart,
				{ xml, workbookModel: chartSpace },
				resolve,
				sheets,
				readSource,
			)
		).xml;
	} catch {
		return undefined;
	}
}
