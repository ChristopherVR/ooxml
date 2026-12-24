// Writes the shapes of one page: a shell entry per shape (nested shapes name their parent) and an
// entry per cell, section, row and other child, so edits to different properties of one shape are
// different entries.
import * as Y from 'yjs';
import { cellId, connectId, entryContent, hasParent, shapeId, shellContent } from './baseline';
import type { DrawingKeys } from './keys';
import { assignPositions } from './order';
import type { PieceEntry } from './pieces';
import { FRAME_CELLS } from './repair-frames';
import {
	type CellEntry,
	type ShapeEntry,
	type SharedDrawing,
	cellEntry,
	shapeEntry,
} from './schema';
import type { ConnectSnapshot, ShapeSnapshot } from './snapshot';

export interface WriteContext {
	shared: SharedDrawing;
	keys: DrawingKeys;
	/** Baseline of what is written or kept by this pass. */
	now: Map<string, string>;
	/** Shared by every entry created or rewritten in this pass. */
	batch: string;
	/** The place of a baseline id in the document order this peer last wrote or applied. */
	rank(id: string): number | undefined;
	write(map: Y.Map<unknown>, key: string, value: unknown): void;
}

/**
 * Writes `local()` when it differs from this peer's baseline (a local edit); otherwise keeps the
 * room's value (a collaborator's change not applied here yet), with the local position. An entry
 * the room no longer holds stays away unless the person changed it: a collaborator removed it, and
 * writing it back would make it this peer's addition, which this peer's undo would then remove.
 * `stamp` records the batch on an entry that is written; `force` writes one that is the same here.
 */
export function syncEntry<T extends { pos?: number; b?: string }>(
	ctx: WriteContext,
	map: Y.Map<unknown>,
	mapKey: string,
	id: string,
	content: string,
	room: T | undefined,
	roomContent: () => string,
	local: () => T,
	stamp = false,
	force = false,
): void {
	ctx.now.set(id, content);
	const base = ctx.keys.known.get(id);
	if (base === content && !room) return;
	const own = force || (base === undefined ? !room || roomContent() !== content : base !== content);
	if (own || !room) {
		const value = local();
		ctx.write(map, mapKey, stamp ? { ...value, b: ctx.batch } : value);
	} else {
		const pos = local().pos;
		ctx.write(map, mapKey, pos === undefined ? room : { ...room, pos });
	}
}

/** Positions for `keys` grouped by `group`, keeping each group's existing increasing order. */
export function groupPositions(
	items: readonly { key: string; group: string }[],
	current: (key: string) => number | undefined,
	rank: (key: string) => number | undefined,
): Map<string, number> {
	const groups = new Map<string, string[]>();
	for (const item of items) groups.set(item.group, [...(groups.get(item.group) ?? []), item.key]);
	const out = new Map<string, number>();
	for (const list of groups.values())
		for (const [key, pos] of assignPositions(list, current, rank)) out.set(key, pos);
	return out;
}

/** Writes the connects of a page or master that are new here. */
export function syncConnects(ctx: WriteContext, connects: readonly ConnectSnapshot[]): void {
	for (const connect of connects) {
		ctx.now.set(connectId(connect.key), '');
		if (!ctx.keys.known.has(connectId(connect.key)))
			ctx.write(ctx.shared.connects, connect.key, connect.entry);
	}
}

/** Writes the shapes of a page, or of a master's content (`page.key` is then its scope). */
export function syncShapes(
	ctx: WriteContext,
	page: { key: string; shapes: readonly ShapeSnapshot[] },
): void {
	const { shared } = ctx;
	const parents = new Map(page.shapes.map((s) => [s.key, s.parent]));
	const shapePos = groupPositions(
		page.shapes.map((s) => ({ key: s.key, group: s.parent ?? '' })),
		(key) => {
			const room = shapeEntry(shared.shapes.get(`${page.key}/${key}`));
			return room && room.parent === parents.get(key) ? room.pos : undefined;
		},
		(key) => {
			const id = shapeId(page.key, key);
			const base = ctx.keys.known.get(id);
			return base !== undefined && hasParent(base, parents.get(key)) ? ctx.rank(id) : undefined;
		},
	);
	for (const shape of page.shapes) {
		const full = `${page.key}/${shape.key}`;
		const room = shapeEntry(shared.shapes.get(full));
		const parent = shape.parent;
		const content = shellContent({ parent, open: shape.open });
		const id = shapeId(page.key, shape.key);
		// A collaborator put it in another group and this peer has not applied that: not moved here.
		const away = room && room.parent !== parent && ctx.keys.known.get(id) === content;
		syncEntry<ShapeEntry>(
			ctx,
			shared.shapes,
			full,
			id,
			content,
			room,
			() => shellContent(room!),
			() => ({
				pos: away ? room.pos : shapePos.get(shape.key)!,
				...(parent !== undefined ? { parent } : {}),
				open: shape.open,
				b: room?.b ?? ctx.batch,
			}),
		);
		// The group is part of what a position says, so a shape that changed groups here says all of
		// its position anew. All of a line goes together: where its ends are decides its other cells.
		const last = ctx.keys.known.get(id);
		const regrouped = last !== undefined && !hasParent(last, parent);
		const line = shape.pieces.some((piece) => piece.path === 'c/BeginX');
		if (regrouped && line) {
			const kept = new Set(shape.pieces.map((piece) => `${full}/${piece.path}`));
			for (const key of [...shared.cells.keys()])
				if (key.startsWith(`${full}/s/Geometry`) && !kept.has(key)) shared.cells.delete(key);
		}
		const piecePos = groupPositions(
			shape.pieces.map((p) => ({ key: p.path, group: p.parent })),
			(path) => cellEntry(shared.cells.get(`${full}/${path}`))?.pos,
			(path) => ctx.rank(cellId(page.key, shape.key, path)),
		);
		for (const piece of shape.pieces) {
			const cellKey = `${full}/${piece.path}`;
			const roomCell = cellEntry(shared.cells.get(cellKey));
			const known = ctx.keys.known.get(cellId(page.key, shape.key, piece.path));
			// The path of a line says so too: that tells a path someone here drew from the file's own.
			const placed =
				FRAME_CELLS.has(piece.path) || (line && (regrouped || piece.path.startsWith('s/Geometry')));
			const text = entryContent(piece.kind === 'leaf' ? { xml: piece.text } : { open: piece.text });
			const local = (): PieceEntry => ({
				pos: piecePos.get(piece.path)!,
				...(piece.kind === 'leaf' ? { xml: piece.text } : { open: piece.text }),
				...(piece.refs ? { r: piece.refs } : {}),
				...(placed && last !== undefined ? { p: parent ?? '' } : {}),
			});
			syncEntry<CellEntry>(
				ctx,
				shared.cells,
				cellKey,
				cellId(page.key, shape.key, piece.path),
				text,
				roomCell,
				() => entryContent(roomCell!),
				local,
				false,
				// Not over a collaborator's new position that has not reached this editor.
				regrouped &&
					placed &&
					(line || !roomCell || known !== text || entryContent(roomCell) === known),
			);
		}
	}
}
