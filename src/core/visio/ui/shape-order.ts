import type { VisioPage, VisioShape } from '../model';
import { visioShows } from '../visibility';
import { hasLockedLayer, topShapeById } from './page-shape-index';

/**
 * Coarse scene admission for Bring to Front, Send to Back and their one-step forms: a shape
 * drawn here (no group, picture or layer) or any stencil shape, Visio's connectors included, off
 * locked layers. What else sits on the page does not matter: only the order of siblings changes.
 * Source display bands and protection are checked by editVsdx.
 */
export function visioOrderingShape(page: VisioPage, shapeId: string): VisioShape | undefined {
	const shape = topShapeById(page, shapeId);
	if (!shape || !visioShows(shape)) return undefined;
	if (shape.masterId) return hasLockedLayer(page, shape) ? undefined : shape;
	return shape.kind === 'shape' &&
		!shape.children.length &&
		!shape.image &&
		!shape.foreignVector &&
		!shape.layerIds?.length
		? shape
		: undefined;
}
