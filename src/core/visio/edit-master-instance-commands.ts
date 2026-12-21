import { fail } from './package-common';

/**
 * Drop a master of the drawing's document stencil on a page, as Visio does: a shape that names the
 * master and carries only its pin, so size, geometry, text and formatting stay inherited. It is
 * named after the master ("Process", then "Process.7") and joins the master's layers. A master
 * with several top-level shapes becomes a group of them (`edit-master-instance-group.ts`).
 * Drawing inches, bottom-left origin; `x`/`y` is where the master's pin (the group's centre)
 * lands. Other edits of the same transaction run after every drop of it.
 */
export interface VisioMasterInstanceEdit {
	type: 'insert-master-instance';
	pageId: string;
	/** ID of the new shape; sub-shapes of a group master take the next free IDs. */
	shapeId: string;
	masterId: string;
	x: number;
	y: number;
	/**
	 * For a connector master (Visio's Dynamic connector): where its ends go. Without them the
	 * connector keeps the master's own ends around the drop point, as a drop in Visio does.
	 */
	begin?: { x: number; y: number };
	end?: { x: number; y: number };
}

const ID = /^[1-9]\d{0,9}$/;

/** Copy and validate the command; page and master admission stay with the transaction. */
export function snapshotMasterInstance(edit: VisioMasterInstanceEdit): VisioMasterInstanceEdit {
	if (typeof edit.pageId !== 'string' || !edit.pageId || edit.pageId.length > 256)
		fail('INVALID_EDIT', 'Invalid edit target.');
	if (typeof edit.shapeId !== 'string' || !ID.test(edit.shapeId) || Number(edit.shapeId) > 2 ** 31)
		fail('INVALID_EDIT', 'Invalid edit shape target.');
	if (typeof edit.masterId !== 'string' || !/^(0|[1-9]\d{0,9})$/.test(edit.masterId))
		fail('INVALID_EDIT', 'Master IDs must be canonical unsigned integers.');
	const ends = [edit.begin, edit.end].filter((point) => point !== undefined);
	if (ends.length === 1) fail('INVALID_EDIT', 'A connector drop needs both ends or neither.');
	for (const point of ends)
		if (typeof point !== 'object' || point === null)
			fail('INVALID_EDIT', 'A connector end must be a point.');
	for (const value of [edit.x, edit.y, ...ends.flatMap((point) => [point.x, point.y])])
		if (typeof value !== 'number' || !Number.isFinite(value) || Math.abs(value) > 1e6)
			fail('INVALID_EDIT', 'The drop point must be finite drawing inches within limits.');
	return {
		type: 'insert-master-instance',
		pageId: edit.pageId,
		shapeId: edit.shapeId,
		masterId: edit.masterId,
		x: edit.x,
		y: edit.y,
		...(edit.begin && edit.end
			? { begin: { x: edit.begin.x, y: edit.begin.y }, end: { x: edit.end.x, y: edit.end.y } }
			: {}),
	};
}
