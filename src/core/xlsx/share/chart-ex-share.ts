// Extended charts (waterfall, funnel, treemap...) as entries of a shared workbook. Their reader and
// writer belong to the chart engine, which a workbook without a chart never loads: the entries are
// read and written there (`chart-ex-codec.ts`) with what the drawings of a room have in common.
import type { PartSpec } from '../collab/keyed';
import { loadedXlsxChartKit, loadXlsxChartEngine, xlsxChartEngineReady } from '../chart-engine';
import type { DrawingObject } from '../model';
import { anchorXml } from '../write/drawing';
import { isPlacedAnchor } from './asset-share';
import type { ChartExDrawing, ChartExSpec } from './chart-ex-codec';
import { isRecord } from './checks';
import { addRules } from './shape-grammar';
import { graft } from './shape-graft';
import { isPlacement, own, placementOf } from './shape-share';
import { isTree, treeOf, treeXml } from './shape-tree';

const TOOLS = {
	addRules,
	anchorXml,
	graft,
	isPlacedAnchor,
	isPlacement,
	isTree,
	own,
	placementOf,
	treeOf,
	treeXml,
};
export type ShareTools = typeof TOOLS;

export const isChartEx = (drawing: DrawingObject): drawing is ChartExDrawing =>
	drawing.kind === 'unsupported' &&
	!drawing.shape &&
	!drawing.linkedPicture &&
	drawing.chartExSpace !== undefined;

let loading: Promise<boolean> | undefined;
/** Loads the engine for a chart of someone else; a later chart tries again when that failed. */
const load = (): void => {
	loading ??= loadXlsxChartEngine().then(
		() => true,
		() => {
			loading = undefined;
			return false;
		},
	);
};

/** The load under way, after which the room is to be read again. */
export const pendingChartEx = (): Promise<boolean> | undefined =>
	xlsxChartEngineReady() ? undefined : loading;

/** Whether a room can carry this chart as it is. */
export const sharedChartExAccepted = (drawing: DrawingObject): boolean =>
	isChartEx(drawing) && loadedXlsxChartKit()?.chartExSpec(TOOLS).encode(drawing) !== undefined;

export function chartExSpec(): PartSpec<ChartExDrawing> {
	let spec: ChartExSpec | undefined;
	const ready = (): ChartExSpec | undefined => (spec ??= loadedXlsxChartKit()?.chartExSpec(TOOLS));
	return {
		encode: (drawing) => ready()?.encode(drawing),
		decode: (raw) => {
			if (!ready()) load();
			return spec?.decode(raw);
		},
		natural: (raw) =>
			isRecord(raw) && Array.isArray(raw.id) && isRecord(raw.id[1])
				? String(raw.id[1].name)
				: undefined,
		adopt: (decoded, local) => {
			if (local) ready()?.adopt(decoded, local);
		},
		recall: true,
	};
}
