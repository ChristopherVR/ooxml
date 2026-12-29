/** How a callout looks. The first design of a kind is the one it has when none is named. */
export const VISIO_DATA_GRAPHIC_DESIGNS = {
	text: ['box', 'plain', 'underline'],
	bar: ['bar', 'steps', 'slider'],
	icon: ['circle', 'arrow', 'signal'],
} as const;
export type VisioDataGraphicDesign =
	(typeof VISIO_DATA_GRAPHIC_DESIGNS)[keyof typeof VISIO_DATA_GRAPHIC_DESIGNS][number];

export const isVisioDataGraphicDesign = (
	kind: string,
	design: unknown,
): design is VisioDataGraphicDesign =>
	Object.hasOwn(VISIO_DATA_GRAPHIC_DESIGNS, kind) &&
	(
		VISIO_DATA_GRAPHIC_DESIGNS[
			kind as keyof typeof VISIO_DATA_GRAPHIC_DESIGNS
		] as readonly unknown[]
	).includes(design);

/** The User row of a callout that names its design. A callout without it has its kind's first. */
export const CALLOUT_DESIGN_ROW = 'ooxmlCalloutDesign';
