import { editVsdxDataGraphics } from './edit-data-graphic';
import type { VisioSetDataGraphicEdit } from './edit-data-graphic-commands';
import { isDataGraphicOwner } from './edit-data-graphic-owner';
import { ON_GROUP, ON_SHAPE } from './edit-data-graphic-reach';
import { graphicPageShapes } from './edit-data-graphic-page';
import { readDataGraphicItems } from './edit-data-graphic-refresh';
import { graphicMasters } from './edit-data-graphic-sheets';
import type { VisioEdit } from './edit-commands';
import { shapesOf } from './edit-master-add';
import { openEditablePackage } from './edit-package';
import { operationStep } from './memory-budget';
import type { VisioPackageLimits } from './package-common';
import { visioXml } from './parts';
import { attribute } from './sheet';

/** A shape an edit acts on. */
interface Target {
	pageId: string;
	shapeId: string;
	/** The graphics inside the shape only: the edit takes a shape that has one itself. */
	inside?: boolean;
	/** The shape is no longer there after the edit; `inside` it, unless the edit only ungroups. */
	gone?: 'shape' | 'all';
	copyId?: string;
}

function targetsOf(edits: readonly VisioEdit[]): Target[] {
	const targets: Target[] = [];
	for (const edit of edits) {
		if (edit.type === 'group-shapes' || edit.type === 'assign-layers')
			for (const shapeId of edit.type === 'group-shapes' ? edit.memberIds : edit.shapeIds)
				targets.push({ pageId: edit.pageId, shapeId });
		else if (edit.type === 'delete-shape')
			targets.push({ pageId: edit.pageId, shapeId: edit.shapeId, gone: 'all' });
		else if (edit.type === 'ungroup-shape')
			targets.push({ pageId: edit.pageId, shapeId: edit.shapeId, gone: 'shape' });
		else if (edit.type === 'duplicate-shapes')
			for (const { shapeId, newShapeId: copyId } of edit.copies)
				targets.push({ pageId: edit.pageId, shapeId, copyId });
		else if (
			'shapeId' in edit &&
			edit.shapeId !== undefined &&
			(ON_SHAPE.has(edit.type) || ON_GROUP.has(edit.type))
		)
			targets.push({
				pageId: edit.pageId,
				shapeId: edit.shapeId,
				...(ON_GROUP.has(edit.type) ? { inside: true } : {}),
			});
	}
	return targets;
}

/** The shapes of a tree that carry a graphic, the top one included. */
function ownersIn(top: Element): Element[] {
	const found: Element[] = [];
	const pending = [top];
	while (pending.length) {
		const shape = pending.pop()!;
		if (isDataGraphicOwner(shape)) found.push(shape);
		pending.push(...shapesOf(shape));
	}
	return found;
}

/**
 * Resizing, deleting or copying a shape that has a data graphic acts on the shape, not on the
 * callouts that follow it, and so does an edit of a group that holds such a shape. The graphic is
 * taken off the shape for the edit and written again
 * afterwards, laid out for the shape's new size, on the shape and on its copies.
 */
export async function stripDataGraphics(
	input: Uint8Array,
	edits: readonly VisioEdit[],
	limits: VisioPackageLimits,
	maxOutput: number,
	deadline: number,
): Promise<{ bytes: Uint8Array; restore: VisioSetDataGraphicEdit[] } | undefined> {
	const off = await takeOff(input, targetsOf(edits), limits, maxOutput, deadline);
	const restore = [...(off?.restore ?? []), ...pastedGraphics(edits)];
	return restore.length || off ? { bytes: off?.bytes ?? input, restore } : undefined;
}

/** A copy of the drawing where the graphics of these shapes are off, and what they were. */
export async function detachDataGraphics(
	input: Uint8Array,
	pageId: string,
	shapeIds: readonly string[],
	limits: VisioPackageLimits,
	deadline: number,
): Promise<{ bytes: Uint8Array; items: VisioSetDataGraphicEdit[] } | undefined> {
	const targets = shapeIds.map((shapeId) => ({ pageId, shapeId }));
	const off = await takeOff(input, targets, limits, limits.maxInputBytes, deadline);
	return off && { bytes: off.bytes, items: off.restore };
}

/** The graphics that pasted shapes had when they were captured, for the copies. */
function pastedGraphics(edits: readonly VisioEdit[]): VisioSetDataGraphicEdit[] {
	return edits.flatMap((edit) =>
		edit.type === 'paste-shapes'
			? (edit.clipboard.graphics ?? []).flatMap(({ shapeId, items }) => {
					const copy = edit.copies.find((item) => item.shapeId === shapeId)?.newShapeId;
					return copy
						? [
								{
									type: 'set-data-graphic' as const,
									pageId: edit.pageId,
									shapeId: copy,
									items: [...items],
								},
							]
						: [];
				})
			: [],
	);
}

/** The graphics these targets have, and what is left of them after the edit. */
async function graphicsOf(
	input: Uint8Array,
	targets: readonly Target[],
	limits: VisioPackageLimits,
): Promise<{ strip: VisioSetDataGraphicEdit[]; restore: VisioSetDataGraphicEdit[] }> {
	const { pkg, pages } = await openEditablePackage(input, limits, () => undefined);
	const masters = graphicMasters(pkg);
	const pageShapes = new Map<string, Map<string, Element>>();
	const owners = new Map<Element, Element[]>();
	const strip = new Map<string, VisioSetDataGraphicEdit>();
	const restore = new Map<string, VisioSetDataGraphicEdit>();
	const gone = new Set<string>();
	const key = (pageId: string, shapeId: string) => `${pageId}/${shapeId}`;
	for (const target of targets) {
		const path = pages.get(target.pageId);
		if (!path) continue;
		const { pageId } = target;
		let shapes = pageShapes.get(path);
		if (!shapes)
			pageShapes.set(path, (shapes = graphicPageShapes(await visioXml(pkg, path, 'PageContents'))));
		const top = shapes.get(target.shapeId);
		// Many edits of one large group walk it once.
		if (top && !owners.has(top)) owners.set(top, ownersIn(top));
		for (const owner of (top && owners.get(top)) ?? []) {
			if (target.inside && owner === top) continue;
			const shapeId = attribute(owner, 'ID') ?? '';
			const id = key(pageId, shapeId);
			const items = strip.has(id)
				? restore.get(id)?.items
				: await readDataGraphicItems(owner, masters);
			if (!items) continue;
			const edit = { type: 'set-data-graphic', pageId, shapeId } as const;
			strip.set(id, { ...edit, items: [] });
			restore.set(id, { ...edit, items });
			if (target.gone === 'all' || (target.gone && owner === top)) gone.add(id);
			if (target.copyId && owner === top)
				restore.set(key(pageId, target.copyId), { ...edit, shapeId: target.copyId, items });
		}
	}
	return {
		strip: [...strip.values()],
		restore: [...restore].filter(([id]) => !gone.has(id)).map(([, edit]) => edit),
	};
}

async function takeOff(
	input: Uint8Array,
	targets: readonly Target[],
	limits: VisioPackageLimits,
	maxOutput: number,
	deadline: number,
): Promise<{ bytes: Uint8Array; restore: VisioSetDataGraphicEdit[] } | undefined> {
	// The drawing read here is let go before the graphics are taken off it.
	const { strip, restore } = await operationStep(limits, () => graphicsOf(input, targets, limits));
	if (!strip.length) return undefined;
	const stripped = await editVsdxDataGraphics(
		input,
		strip,
		limits,
		maxOutput,
		deadline,
		() => undefined,
	);
	return { bytes: stripped.bytes, restore };
}
