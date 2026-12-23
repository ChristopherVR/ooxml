import { isStencilMasterChange } from './edit-change-shape-commands';
import type { VisioMasterInstanceEdit } from './edit-master-instance-commands';
import { fail } from './package-common';
import { visioBuiltInMaster } from './stencil-masters';

/**
 * Drop a master of a built-in stencil (Basic Shapes, Basic Flowchart Shapes, Arrow Shapes...) on
 * a page, as Visio does: the master is copied into the drawing's document stencil the first time,
 * and the page gets an instance of it. `master` is the stencil master id (`rectangle`,
 * `flowchart-process`); `x`/`y` is where its pin lands, in drawing inches from the bottom left.
 * Other edits of the same transaction run after every drop of it, so a drop can be styled or
 * connected in one call.
 */
export interface VisioStencilMasterDropEdit {
	type: 'drop-stencil-master';
	pageId: string;
	/** ID of the new shape. */
	shapeId: string;
	/** A built-in master id, or the master's ID inside `stencil` when that is given. */
	master: string;
	/**
	 * The bytes of an opened stencil file (.vssx, .vstx or a drawing) the master comes from: the
	 * master is copied from it into the drawing's masters part the first time.
	 */
	stencil?: Uint8Array;
	x: number;
	y: number;
}

type Drop = VisioMasterInstanceEdit | VisioStencilMasterDropEdit;
export const isVisioMasterDrop = (edit: { type: string }): edit is Drop =>
	edit.type === 'insert-master-instance' || edit.type === 'drop-stencil-master';

/** An edit that first adds a master to the drawing or places an instance of one. */
export const bringsMaster = (edit: { type: string }): boolean =>
	isVisioMasterDrop(edit) || isStencilMasterChange(edit);

const ID = /^[1-9]\d{0,9}$/;
const MASTER_ID = /^\d{1,10}$/;

/** Copy and validate the command; page admission stays with the transaction. */
export function snapshotStencilMasterDrop(
	edit: VisioStencilMasterDropEdit,
): VisioStencilMasterDropEdit {
	if (typeof edit.pageId !== 'string' || !edit.pageId || edit.pageId.length > 256)
		fail('INVALID_EDIT', 'Invalid edit target.');
	if (typeof edit.shapeId !== 'string' || !ID.test(edit.shapeId) || Number(edit.shapeId) > 2 ** 31)
		fail('INVALID_EDIT', 'Invalid edit shape target.');
	if (edit.stencil !== undefined) {
		if (!(edit.stencil instanceof Uint8Array) || !edit.stencil.length)
			fail('INVALID_EDIT', 'The stencil must be package bytes.');
		if (typeof edit.master !== 'string' || !MASTER_ID.test(edit.master))
			fail('INVALID_EDIT', 'The stencil has no such master.');
	} else if (typeof edit.master !== 'string' || !visioBuiltInMaster(edit.master))
		fail('INVALID_EDIT', 'The stencil has no such master.');
	for (const value of [edit.x, edit.y])
		if (typeof value !== 'number' || !Number.isFinite(value) || Math.abs(value) > 1e6)
			fail('INVALID_EDIT', 'The drop point must be finite drawing inches within limits.');
	return {
		type: 'drop-stencil-master',
		pageId: edit.pageId,
		shapeId: edit.shapeId,
		master: edit.master,
		...(edit.stencil ? { stencil: edit.stencil.slice() } : {}),
		x: edit.x,
		y: edit.y,
	};
}
