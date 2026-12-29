import { fail } from './package-common';

/**
 * Home > Editing > Layers > Assign to Layer: replace the layer membership (LayerMember) of
 * top-level shapes on one page with `layerIds`, plus any `newLayers` added to the page's Layer
 * section first. An empty membership removes the shapes from every layer.
 */
export interface VisioAssignLayersEdit {
	type: 'assign-layers';
	pageId: string;
	shapeIds: readonly string[];
	/** Existing page layer IDs (Layer row IX values). */
	layerIds: readonly string[];
	/** Names of layers to add to the page; their new IDs are appended to the membership. */
	newLayers?: readonly string[];
}

export const VISIO_LAYER_NAME_LIMIT = 255;
const shapeId = /^[1-9]\d{0,9}$/;
const layerId = /^(0|[1-9]\d{0,9})$/;

/** A layer name Visio would accept: trimmed, short, no control characters or separators. */
export function isVisioLayerName(value: unknown): boolean {
	return (
		typeof value === 'string' &&
		value.trim() === value &&
		value.length > 0 &&
		value.length <= VISIO_LAYER_NAME_LIMIT &&
		!/[\u0000-\u001f\u007f;]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/u.test(
			value,
		)
	);
}

/** Copy and validate the command; page admission stays with the transaction. */
export function snapshotAssignLayers(edit: VisioAssignLayersEdit): VisioAssignLayersEdit {
	if (typeof edit.pageId !== 'string' || !edit.pageId || edit.pageId.length > 256)
		fail('INVALID_EDIT', 'Invalid edit target.');
	if (!Array.isArray(edit.shapeIds) || !edit.shapeIds.length || edit.shapeIds.length > 1000)
		fail('INVALID_EDIT', 'Layer assignment needs between one and 1000 shapes.');
	const shapeIds = Array.from(edit.shapeIds, (id: unknown) => {
		if (typeof id !== 'string' || !shapeId.test(id) || Number(id) > 0xffffffff)
			fail('INVALID_EDIT', 'Layer assignment shape IDs must be canonical positive integers.');
		return id;
	});
	if (!Array.isArray(edit.layerIds) || edit.layerIds.length > 1000)
		fail('INVALID_EDIT', 'Layer assignment accepts at most 1000 layers.');
	const layerIds = Array.from(edit.layerIds, (id: unknown) => {
		if (typeof id !== 'string' || !layerId.test(id) || Number(id) > 0xffffffff)
			fail('INVALID_EDIT', 'Layer IDs must be canonical unsigned integers.');
		return id;
	});
	const newLayers =
		edit.newLayers === undefined
			? undefined
			: Array.isArray(edit.newLayers) && edit.newLayers.length <= 100
				? Array.from(edit.newLayers, (name: unknown) => {
						if (!isVisioLayerName(name))
							fail('INVALID_EDIT', 'New layer names need 1 to 255 characters without semicolons.');
						return name as string;
					})
				: fail('INVALID_EDIT', 'At most 100 new layers can be added at once.');
	if (new Set(shapeIds).size !== shapeIds.length || new Set(layerIds).size !== layerIds.length)
		fail('INVALID_EDIT', 'Layer assignment shapes and layers must be unique.');
	if (newLayers && new Set(newLayers.map((name) => name.toLowerCase())).size !== newLayers.length)
		fail('INVALID_EDIT', 'New layer names must be unique.');
	return {
		type: 'assign-layers',
		pageId: edit.pageId,
		shapeIds,
		layerIds,
		...(newLayers?.length ? { newLayers } : {}),
	};
}

/**
 * Home > Editing > Layers > Layer Properties: set a page layer's Visible, Print, Lock, Snap or Glue flag, its
 * color or the transparency of that color. These are the corresponding cells of the layer's row in the page's
 * Layer section. Omitted properties are left as they are.
 */
export interface VisioLayerPropertiesEdit {
	type: 'set-layer-properties';
	pageId: string;
	/** The page layer ID (Layer row IX). */
	layerId: string;
	visible?: boolean;
	print?: boolean;
	lock?: boolean;
	snap?: boolean;
	glue?: boolean;
	/** The color its shapes are painted in, as `#rrggbb`; null gives each shape its own colors. */
	color?: string | null;
	/** How far that color lets through what is behind it, from 0 to 1. */
	colorTransparency?: number;
}

export const LAYER_FLAGS = [
	['visible', 'Visible'],
	['print', 'Print'],
	['lock', 'Lock'],
	['snap', 'Snap'],
	['glue', 'Glue'],
] as const;

/** Copy and validate the command; page admission stays with the transaction. */
export function snapshotLayerProperties(edit: VisioLayerPropertiesEdit): VisioLayerPropertiesEdit {
	if (typeof edit.pageId !== 'string' || !edit.pageId || edit.pageId.length > 256)
		fail('INVALID_EDIT', 'Invalid edit target.');
	if (typeof edit.layerId !== 'string' || !/^(0|[1-9]\d{0,9})$/.test(edit.layerId))
		fail('INVALID_EDIT', 'Layer IDs must be canonical unsigned integers.');
	const result: VisioLayerPropertiesEdit = {
		type: 'set-layer-properties',
		pageId: edit.pageId,
		layerId: edit.layerId,
	};
	for (const [key] of LAYER_FLAGS) {
		const value = edit[key];
		if (value === undefined) continue;
		if (typeof value !== 'boolean') fail('INVALID_EDIT', 'Layer flags are true or false.');
		result[key] = value;
	}
	const { color, colorTransparency } = edit;
	if (color !== undefined) {
		if (color !== null && (typeof color !== 'string' || !/^#[0-9a-f]{6}$/i.test(color)))
			fail('INVALID_EDIT', 'A layer color is #rrggbb, or null for none.');
		result.color = color && color.toLowerCase();
	}
	if (colorTransparency !== undefined) {
		if (
			typeof colorTransparency !== 'number' ||
			!(colorTransparency >= 0 && colorTransparency <= 1)
		)
			fail('INVALID_EDIT', 'The transparency of a layer color is a fraction from 0 to 1.');
		result.colorTransparency = colorTransparency;
	}
	if (Object.keys(result).length === 3)
		fail('INVALID_EDIT', 'A layer edit needs at least one property.');
	return result;
}
