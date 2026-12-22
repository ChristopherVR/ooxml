/**
 * Saves an edited classic chart part through the shared chart core
 * (docs/shared/agnostic-core-plan.md, chart step C3): the part as stored is read by
 * `parseChartSpace`, the edits planned by `planNeutralChartSave` are applied
 * with the `chart/edit` operations and the result is written by
 * the shared source-backed writer, retaining no-op bytes and carried top-level children.
 * A part the neutral parser reports content it cannot preserve in, or an edit
 * no family claims yet, returns `undefined` so the caller keeps the
 * object-tree writers for it.
 *
 * @module utils/chart-neutral-save
 */

import {
	chartIssuesLostOnWrite,
	chartSpaceSeries,
	joinChartGroups,
	setChartPivotFormatsXml,
	setChartPrintSettingsXml,
	setChartUserShapesReference,
	type ChartSpace,
} from '../../../chart/index';
import {
	readChartSpaceSource,
	writeParsedChartSpace,
	type ChartSpaceSource,
} from '../../../chart/keep-source';
import type { PptxChartData } from '../types';
import { planNeutralChartSave } from './chart-neutral-save-plan';
import {
	keepsSeriesOrder,
	movedSeriesOrder,
	orderWithinGroups,
	reorderChartDataSeries,
} from './chart-series-order';

/**
 * Chart part elements the package adapter encoded for a save: the print settings and pivot formats
 * (`null` removes the element) and the user shapes relationship id (`null` removes the reference).
 */
export interface NeutralChartPackageElements {
	printSettings?: string | null;
	pivotFormats?: string | null;
	/** `undefined` keeps the authored reference (the drawing on disk already matched). */
	userShapes?: string | null | undefined;
}

export interface NeutralChartSave {
	xml: string;
	/** Rebase these caches atomically with a new embedded worksheet before committing the part. */
	workbookModel?: ChartSpace;
	/** The `c:idx` of each series of the edited data, whose order joined groups may not keep. */
	seriesIndexes?: (number | undefined)[];
	/**
	 * The edited data's position of each written series, when the part lists them in another order:
	 * joined groups moved some, or the data lists them as a part with other groups does.
	 */
	seriesOrder?: number[];
	/** The workbook already holds the chart's data, on a sheet made for this save. */
	workbookRebased?: boolean;
}

/** Whether every series has an index no other has. */
const identified = (indexes: readonly (number | undefined)[]): boolean =>
	!indexes.includes(undefined) && new Set(indexes).size === indexes.length;

/** Whether `after` lists the series it shares with `before` in another order. */
function movesSeries(before: PptxChartData, after: PptxChartData): boolean {
	const positions = new Map(before.series.map(({ idx }, at) => [idx, at]));
	let last = -1;
	for (const { idx } of after.series) {
		const at = idx === undefined ? undefined : positions.get(idx);
		if (at === undefined) continue;
		if (at < last) return true;
		last = at;
	}
	return false;
}

/**
 * `xml` (the part as stored, which `before` describes) saved with the edits that make it `after`,
 * or `undefined` when the shared core cannot save this part or this edit yet.
 */
export function saveChartPartThroughNeutral(
	xml: string,
	before: PptxChartData,
	after: PptxChartData,
	options: {
		elements?: NeutralChartPackageElements | undefined;
		readSource?: ((xml: string) => ChartSpaceSource) | undefined;
		/**
		 * The caller keeps the data in its own series order (a shared session) and finds each series
		 * by its `c:idx`: chart groups are not joined where series lack one or share it.
		 */
		keepSeriesOrder?: boolean;
	} = {},
): NeutralChartSave | undefined {
	const read = options.readSource ?? readChartSpaceSource;
	// Data that lists its series in another order than `before` may cross the part's groups.
	let listed: number[] | undefined;
	if (movesSeries(before, after)) {
		try {
			const { groups } = read(xml).chartSpace.plotArea;
			listed = orderWithinGroups(
				groups.map(({ series }) => series.map(({ index }) => index)),
				after.series.map(({ idx }) => idx),
			);
		} catch {
			return undefined;
		}
		if (listed && !keepsSeriesOrder(listed)) {
			after = structuredClone(after);
			reorderChartDataSeries(after, listed);
		} else listed = undefined;
	}
	const plan = planNeutralChartSave(before, after);
	if (!plan) return undefined;
	const elements = options.elements ?? {};
	// An element the plan needs and the package adapter did not encode leaves the object-tree path.
	if (plan.packageElements?.some((name) => !Object.hasOwn(elements, name))) return undefined;
	let space: ChartSpace;
	let written: string;
	let seriesIndexes: (number | undefined)[];
	let seriesOrder: number[] | undefined;
	try {
		const parsed = read(xml);
		if (chartIssuesLostOnWrite(parsed.issues).length > 0) return undefined;
		space = parsed.chartSpace;
		for (const edit of plan.edits) space = edit(space);
		seriesIndexes = chartSpaceSeries(space).map((series) => series.index);
		if (plan.joinGroups && (!options.keepSeriesOrder || identified(seriesIndexes))) {
			space = joinChartGroups(space, parsed.chartSpace);
			seriesOrder = movedSeriesOrder(
				seriesIndexes,
				chartSpaceSeries(space).map((series) => series.index),
			);
		}
		for (const name of plan.packageElements ?? []) {
			if (name === 'printSettings')
				space = setChartPrintSettingsXml(space, elements.printSettings!);
			if (name === 'pivotFormats') space = setChartPivotFormatsXml(space, elements.pivotFormats!);
			if (name === 'userShapes' && elements.userShapes !== undefined)
				space = setChartUserShapesReference(space, elements.userShapes);
		}
		written = writeParsedChartSpace(parsed, space);
	} catch {
		// An edit the shared operation rejects (an axis bound past the other, a missing axis), or a
		// model the shared writer refuses to write, is left to the object-tree writers, which report
		// or ignore it as they always have, instead of losing the whole part's save.
		return undefined;
	}
	if (listed) {
		// Both described the reordered copy; the caller's data still has its own order.
		const from = listed;
		const indexes = [...seriesIndexes];
		from.forEach((at, position) => (indexes[at] = seriesIndexes[position]));
		seriesIndexes = indexes;
		const order = seriesOrder?.map((position) => from[position]!) ?? from;
		seriesOrder = keepsSeriesOrder(order) ? undefined : order;
	}
	return {
		xml: written,
		...(seriesOrder ? { seriesOrder } : {}),
		...(plan.rebuildWorkbook ? { workbookModel: space, seriesIndexes } : {}),
	};
}
