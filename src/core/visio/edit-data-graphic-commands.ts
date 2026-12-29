import { isVisioDataGraphicDesign, type VisioDataGraphicDesign } from './data-graphic-design-names';
import type { NativeDataGraphicKind } from './data-graphic-masters';
import { VISIO_DATA_GRAPHIC_POSITIONS, type VisioDataGraphicPosition } from './data-graphic-place';
import { fail } from './package-common';

/** One callout of a native data graphic. */
export interface VisioDataGraphicItemSpec {
	kind: NativeDataGraphicKind;
	/** The owner's Shape Data row (its name, not its label) the callout reads. */
	field: string;
	position?: VisioDataGraphicPosition;
	/** How the callout looks, one of its kind's (`VISIO_DATA_GRAPHIC_DESIGNS`). */
	design?: VisioDataGraphicDesign;
	/** The range of a bar or an icon set; the owner's values decide it when absent. */
	min?: number;
	max?: number;
}

/**
 * Make a shape's data graphic exactly these callouts: Visio's structure for it (the shape
 * becomes a group, each callout an instance of a callout master that reads the shape's Shape
 * Data by formula, the graphic a hidden data graphic master named by the shape's
 * `User.visDGDisplayFormat`). An empty list removes the graphic. An instance of a stencil master
 * keeps its master, and a group its members; a member that belongs to a master is refused.
 */
export interface VisioSetDataGraphicEdit {
	type: 'set-data-graphic';
	pageId: string;
	shapeId: string;
	items: VisioDataGraphicItemSpec[];
}

export const isVisioDataGraphicEdit = (edit: { type: string }): edit is VisioSetDataGraphicEdit =>
	edit.type === 'set-data-graphic';

const ID = /^[1-9]\d{0,9}$/;
const MAX_ITEMS = 24;

export function snapshotDataGraphicEdit(edit: VisioSetDataGraphicEdit): VisioSetDataGraphicEdit {
	if (typeof edit.pageId !== 'string' || !edit.pageId || edit.pageId.length > 256)
		fail('INVALID_EDIT', 'Invalid edit target.');
	if (typeof edit.shapeId !== 'string' || !ID.test(edit.shapeId) || Number(edit.shapeId) > 2 ** 31)
		fail('INVALID_EDIT', 'Invalid edit shape target.');
	if (!Array.isArray(edit.items) || edit.items.length > MAX_ITEMS)
		fail('INVALID_EDIT', 'A data graphic has at most 24 items.');
	return {
		type: 'set-data-graphic',
		pageId: edit.pageId,
		shapeId: edit.shapeId,
		items: edit.items.map((item) => {
			if (!['text', 'bar', 'icon'].includes(item.kind))
				fail('INVALID_EDIT', 'Unknown data graphic item kind.');
			if (typeof item.field !== 'string' || !/^[\p{L}_][\p{L}\p{N}_]{0,127}$/u.test(item.field))
				fail('INVALID_EDIT', 'A data graphic item reads a Shape Data row by name.');
			if (item.position !== undefined && !VISIO_DATA_GRAPHIC_POSITIONS.includes(item.position))
				fail('INVALID_EDIT', 'Unknown data graphic position.');
			if (item.design !== undefined && !isVisioDataGraphicDesign(item.kind, item.design))
				fail('INVALID_EDIT', 'Unknown data graphic design.');
			for (const value of [item.min, item.max])
				if (value !== undefined && (typeof value !== 'number' || !Number.isFinite(value)))
					fail('INVALID_EDIT', 'A data graphic range must be finite numbers.');
			return {
				kind: item.kind,
				field: item.field,
				...(item.position ? { position: item.position } : {}),
				...(item.design ? { design: item.design } : {}),
				...(item.min === undefined ? {} : { min: item.min }),
				...(item.max === undefined ? {} : { max: item.max }),
			};
		}),
	};
}
