import { fail } from './package-common';

/** The commands of Visio's Developer > Operations menu that make new outlines of the selected ones. */
export const VISIO_OPERATIONS = [
	'union',
	'combine',
	'fragment',
	'intersect',
	'subtract',
	'join',
	'trim',
	'offset',
] as const;
export type VisioOperation = (typeof VISIO_OPERATIONS)[number];

/**
 * Work new shapes out of the outlines of top-level shapes, as one transaction. The new shapes look
 * like the first shape named; the shapes themselves go, except for `offset`, which only adds.
 */
export interface VisioOperationEdit {
	type: 'shape-operation';
	operation: VisioOperation;
	pageId: string;
	/** In the order of the selection: the first gives the look, and is what `subtract` cuts from. */
	shapeIds: readonly string[];
	/** The sheet ID of the first new shape. Further ones take the IDs after it, which must be free. */
	newShapeId: string;
	/** `offset` only: how far from the outlines, in drawing inches. */
	distance?: number;
}

export const VISIO_OPERATION_SHAPES = 200;

/** Copy and validate an operation, before anything of the drawing is read. */
export function snapshotOperationEdit(edit: VisioOperationEdit): VisioOperationEdit {
	const id = (value: unknown): string => {
		if (typeof value !== 'string' || !/^[1-9]\d{0,9}$/.test(value) || Number(value) > 0xffffffff)
			fail('INVALID_EDIT', 'An operation needs shape IDs that are positive whole numbers.');
		return value as string;
	};
	if (typeof edit.pageId !== 'string' || !edit.pageId || edit.pageId.length > 256)
		fail('INVALID_EDIT', 'Invalid page of an operation.');
	if (!VISIO_OPERATIONS.includes(edit.operation)) fail('INVALID_EDIT', 'Unknown operation.');
	if (
		!Array.isArray(edit.shapeIds) ||
		!edit.shapeIds.length ||
		edit.shapeIds.length > VISIO_OPERATION_SHAPES
	)
		fail('INVALID_EDIT', `An operation takes 1 to ${VISIO_OPERATION_SHAPES} shapes.`);
	const shapeIds = Array.from(edit.shapeIds, id);
	const newShapeId = id(edit.newShapeId);
	if (new Set(shapeIds).size !== shapeIds.length || shapeIds.includes(newShapeId))
		fail('INVALID_EDIT', 'The shapes of an operation must differ from each other and its result.');
	const { distance } = edit;
	if ((edit.operation === 'offset') !== (distance !== undefined))
		fail('INVALID_EDIT', 'Offset, and no other operation, takes a distance.');
	if (
		distance !== undefined &&
		(typeof distance !== 'number' || !(distance > 0) || !(distance <= 1000))
	)
		fail('INVALID_EDIT', 'Offset needs a distance above 0 and up to 1000 inches.');
	return {
		type: 'shape-operation',
		operation: edit.operation,
		pageId: edit.pageId,
		shapeIds,
		newShapeId,
		...(distance === undefined ? {} : { distance }),
	};
}
