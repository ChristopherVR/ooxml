// A 3D model of a shared workbook: a self-contained GLB file with a checked raster preview, its name,
// place and scale. The camera, the lights and the rotation a model of a file has are in the markup of
// that file and stay with the peer that opened it.
import { isSelfContainedGlb } from '../../drawingml/glb-import';
import type { PartSpec } from '../collab/keyed';
import type { DrawingObject, Model3DObject, Workbook } from '../model';
import {
	acceptsFile,
	type AssetCodecs,
	type AssetDetails,
	type AssetKind,
	assetSpec,
	filesOf,
	isPlacedAnchor,
	pendingAsset,
	SheetAllowance,
} from './asset-share';
import { hasOnly, isRecord } from './checks';
import { isObjectDrawing, objectDetails } from './object-share';
import { isXmlText } from './shape-grammar';

export const isModel = (drawing: DrawingObject): drawing is Model3DObject =>
	drawing.kind === 'model3d';

type ModelInfo = Pick<Model3DObject, 'name' | 'anchor' | 'metersPerModelUnit'>;

const INFO = {
	anchor: isPlacedAnchor,
	name: (v: unknown) => isXmlText(v, 255),
	metersPerModelUnit: (v: unknown) => typeof v === 'number' && v >= 1e-9 && v <= 1e9,
};

const isInfo = (raw: unknown): raw is ModelInfo =>
	isRecord(raw) && hasOnly(raw, INFO) && INFO.anchor(raw.anchor) && INFO.name(raw.name);

const accepts = (bytes: Uint8Array | undefined): bytes is Uint8Array =>
	acceptsFile(bytes, 'model', isSelfContainedGlb);

export function modelDetails(
	workbook: Workbook,
	model: Model3DObject,
): AssetDetails<ModelInfo> | undefined {
	if (model.localOnly) return undefined;
	const { anchor, name, metersPerModelUnit } = model;
	const info = { anchor, name, ...(metersPerModelUnit !== undefined && { metersPerModelUnit }) };
	const bytes = filesOf(workbook, model);
	return isInfo(info) && accepts(bytes) ? { info, bytes } : undefined;
}

const MODELS: AssetKind<Model3DObject, ModelInfo> = {
	details: modelDetails,
	isInfo,
	accepts,
	part: () => ['media/model3d', 'glb'],
	build: (info, files, local, same) => ({
		kind: 'model3d',
		...info,
		...files,
		...(same &&
			local?.sourceXml &&
			local.name === info.name &&
			local.metersPerModelUnit === info.metersPerModelUnit && { sourceXml: local.sourceXml }),
	}),
};

/** The embedded documents of a sheet come first in the one limit that both lists have. */
function chargeObjects(workbook: Workbook, drawings: readonly DrawingObject[]): SheetAllowance {
	const space = new SheetAllowance();
	for (const drawing of drawings) {
		if (!isObjectDrawing(drawing) || pendingAsset(drawing) === 'limit') continue;
		const entry = objectDetails(workbook, drawing);
		if (entry) space.take(entry.bytes);
	}
	return space;
}

export function modelSpec(codecs: AssetCodecs): PartSpec<Model3DObject> {
	const { files, workbook } = codecs;
	files.incoming ??= chargeObjects(workbook, files.sheet.drawings);
	files.outgoing ??= chargeObjects(workbook, files.sheet.drawings);
	return assetSpec(codecs, MODELS);
}
