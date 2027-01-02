// 3D models, linked pictures and extended charts are in few shared workbooks, so what carries them
// loads apart (`late-kit.ts`): `loadSharedDrawings` beforehand, as the editor does when it joins a
// room, or else when the first one is met. It takes what it shares with the code here as an argument
// (`TOOLS`), which keeps that code whole for everybody who never needs it.
import { isSelfContainedGlb } from '../../drawingml/glb-import';
import { parseTransform } from '../../drawingml/drawing-geometry';
import { pictureAddress } from '../../opc/picture-address';
import { NS, buildXml, first, parseXml } from '../../xml/index';
import { loadedXlsxChartKit, loadXlsxChartEngine, xlsxChartEngineReady } from '../chart-engine';
import type { PartSpec } from '../collab/keyed';
import { patchHidden } from '../edit/hidden';
import { engine, engineState } from '../engine-registry';
import type { DrawingObject, Workbook } from '../model';
import { drawingContent } from '../read/drawing';
import { nonVisual } from '../read/drawing-frames';
import { linkedPictureAt } from '../read/linked-picture';
import { boolAttr } from '../read/xml-util';
import { anchorXml } from '../write/drawing-anchor';
import {
	acceptsFile,
	type AssetCodecs,
	assetSpec,
	filesOf,
	isPlacedAnchor,
	pendingAsset,
	SheetAllowance,
} from './asset-share';
import { hasOnly, isRecord, isReference, sameJson } from './checks';
import { drawnListOf, LATE_LISTS, type LateList } from './drawn';
import type { LateKit } from './late-kit';
import { isObjectDrawing, objectDetails } from './object-share';
import { addRules, isXmlText } from './shape-grammar';
import { graft } from './shape-graft';
import { PLACE, placeOf, placeXml } from './shape-node';
import { isPlacement, own, placementOf } from './shape-share';
import { isTree, treeOf, treeXml } from './shape-tree';

const TOOLS = {
	NS,
	PLACE,
	SheetAllowance,
	acceptsFile,
	addRules,
	anchorXml,
	assetSpec,
	boolAttr,
	buildXml,
	chartKit: loadedXlsxChartKit,
	drawingContent,
	filesOf,
	first,
	graft,
	hasOnly,
	isObjectDrawing,
	isPlacedAnchor,
	isPlacement,
	isRecord,
	isReference,
	isSelfContainedGlb,
	isTree,
	isXmlText,
	linkedPictureAt,
	nonVisual,
	objectDetails,
	own,
	parseTransform,
	parseXml,
	patchHidden,
	pendingAsset,
	pictureAddress,
	placeOf,
	placeXml,
	placementOf,
	sameJson,
	treeOf,
	treeXml,
};
export type LateTools = typeof TOOLS;

const late = engine(
	engineState<LateKit>('xlsx.lateShare.v1'),
	() => import('./late-kit').then(({ lateKit }) => lateKit(TOOLS)),
	'The code of a shared drawing has not loaded (await loadSharedDrawings()).',
);

/** Loads what carries these drawings. One that is inserted after that is sent at once. */
export const loadSharedDrawings = late.load;

const isReady = (list: LateList): boolean =>
	late.ready() && (list !== 'chartex' || xlsxChartEngineReady());

/** The kit once it can tell about a drawing of `list`; asking loads it. */
export const lateKitFor = (list: LateList): LateKit | undefined => {
	if (isReady(list)) return late.kit();
	void load(list);
	return undefined;
};

const loading = new Map<LateList, Promise<boolean>>();
const failed = new Set<LateList>();
function load(list: LateList): Promise<boolean> {
	let run = loading.get(list);
	if (!run) {
		run = Promise.all([late.load(), list === 'chartex' && loadXlsxChartEngine()]).then(
			() => loading.delete(list),
			// The next drawing tries again.
			() => {
				loading.delete(list);
				failed.add(list);
				return false;
			},
		);
		loading.set(list, run);
	}
	return run;
}

/** The load under way for a list, after which the room is to be read again. */
export const pendingLate = (list: LateList) => () =>
	isReady(list) ? undefined : loading.get(list);

/**
 * What has to load before `workbook` can be compared with a room at all, because it has such
 * drawings itself; undefined when that is nothing, or when it did not load before.
 */
export function prepareLate(workbook: Workbook): Promise<unknown> | undefined {
	const lists = LATE_LISTS.filter(
		(list) =>
			!isReady(list) &&
			!failed.has(list) &&
			workbook.sheets.some((sheet) => sheet.drawings.some((item) => drawnListOf(item) === list)),
	);
	return lists.length ? Promise.all(lists.map(load)) : undefined;
}

/** How a room carries the drawings of `list`. Until that has loaded nothing is sent or read. */
export function lateSpec(list: LateList, codecs: AssetCodecs): PartSpec<DrawingObject> {
	const waits = (): undefined => void load(list);
	return isReady(list)
		? late.kit().specs[list](codecs)
		: { encode: waits, decode: waits, recall: true };
}
