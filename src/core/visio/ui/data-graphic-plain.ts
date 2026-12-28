import type { VisioShape } from '../model';

/** The User row Visio keeps on a shape that has a data graphic: it names the graphic's master. */
export const VISIO_DG_DISPLAY_ROW = 'visDGDisplayFormat';

export const visioUserCell = (shape: VisioShape, name: string): string | undefined =>
	shape.userCells?.find((cell) => cell.name === name)?.value;

/** A member that shows a row of its group's Shape Data: a callout of a data graphic. */
export const visioIsCallout = (shape: VisioShape): boolean =>
	visioUserCell(shape, 'visDGField0') !== undefined;

/**
 * True for a shape that carries a data graphic made of callout instances. The callouts of a
 * graphic that belongs to the shape's master are members of the master, not instances.
 */
export const visioHasNativeGraphic = (shape: VisioShape): boolean =>
	shape.children.length > 0 &&
	visioUserCell(shape, VISIO_DG_DISPLAY_ROW) !== undefined &&
	shape.children.some((child) => child.masterId !== undefined && visioIsCallout(child));

/** True for a shape with callouts that Visio made: instances of its masters, without our field row. */
export const visioHasForeignCallouts = (shape: VisioShape): boolean =>
	visioUserCell(shape, VISIO_DG_DISPLAY_ROW) !== undefined &&
	shape.children.some(
		(child) =>
			child.masterId !== undefined &&
			!visioIsCallout(child) &&
			visioUserCell(child, 'visDGDefaultPos') !== undefined,
	);

/**
 * The shape as it is without its data graphic, for deciding what can be done with it: a graphic
 * makes a shape the group of its callouts, but every command still acts on the shape it was.
 */
export function visioPlainShape(shape: VisioShape): VisioShape {
	if (!visioHasNativeGraphic(shape)) return shape;
	const children = shape.children.filter((child) => !visioIsCallout(child));
	return { ...shape, children, kind: children.length ? shape.kind : 'shape' };
}
