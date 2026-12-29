import type { VisioEdit } from '../edit-commands';
import type { VisioPage, VisioShape } from '../model';
import type { VisioDataGraphicItemSpec } from '../edit-data-graphic-commands';
import { CALLOUT_DESIGN_ROW, isVisioDataGraphicDesign } from '../data-graphic-design-names';
import { visioDataGraphicPositionOf, type VisioDataGraphicPosition } from '../data-graphic-place';
import type { VisioDataGraphicConfig } from './data-graphic-config';
import {
	VISIO_DG_DISPLAY_ROW,
	visioHasForeignCallouts,
	visioHasNativeGraphic,
	visioIsCallout,
	visioUserCell,
} from './data-graphic-plain';
import { visioDataGraphicMarker, visioDataGraphicParts } from './data-graphic-rules';

const KINDS: Record<string, VisioDataGraphicConfig['kind']> = {
	'Text Callout': 'text',
	'Data Bar': 'bar',
	'Icon Set': 'icon',
};

/** The callouts of one shape's data graphic, in the order they are stacked. */
export function visioNativeGraphicItems(
	page: VisioPage,
	ownerId: string,
): VisioDataGraphicConfig[] {
	const owner = page.shapes.find((shape) => shape.id === ownerId);
	if (!owner || !visioHasNativeGraphic(owner)) return [];
	return owner.children.filter(visioIsCallout).flatMap((child) => {
		const calloutType = visioUserCell(child, 'msvCalloutType') ?? '';
		// Own keys only; a type "constructor" must not read Object.prototype.
		const kind = Object.hasOwn(KINDS, calloutType) ? KINDS[calloutType] : undefined;
		const field = /^\{(.*)\}$/.exec(visioUserCell(child, 'visDGField0') ?? '')?.[1];
		if (!kind || !field) return [];
		const point = /^PNT\((-?\d+),(-?\d+)\)$/.exec(visioUserCell(child, 'visDGDefaultPos') ?? '');
		const position = point
			? visioDataGraphicPositionOf(Number(point[1]), Number(point[2]))
			: undefined;
		const range = (name: string) => {
			const value = child.shapeData?.find((row) => row.name === name)?.value;
			return typeof value === 'number' ? value : undefined;
		};
		const design = visioUserCell(child, CALLOUT_DESIGN_ROW);
		const [min, max] = [range('msvCalloutPropMin'), range('msvCalloutPropMax')];
		return [
			{
				kind,
				field,
				...(position ? { position } : {}),
				...(isVisioDataGraphicDesign(kind, design) ? { design } : {}),
				...(kind === 'text' || min === undefined ? {} : { min }),
				...(kind === 'text' || max === undefined ? {} : { max }),
			},
		];
	});
}

/** Shapes whose graphic is a native one. */
export const visioNativeGraphicOwners = (page: VisioPage): string[] =>
	page.shapes.filter(visioHasNativeGraphic).map((shape) => shape.id);

/**
 * Whether the next text, bar or icon item on this shape is written natively: a shape or a group,
 * drawn here or an instance of a stencil master, that is not already drawn with marked shapes.
 * Lines, pictures, and containers and their like, whose members mean something, keep the
 * marked-shape drawing; so does a graphic that the shape's master holds, and one without callouts,
 * such as Visio's Color by Value.
 */
export function visioNativeGraphicAccepts(page: VisioPage, shape: VisioShape): boolean {
	if (visioDataGraphicMarker(shape)) return false;
	// The edit refuses beside callouts of Visio and says so; marked shapes would hide the reason.
	if (visioHasNativeGraphic(shape) || visioHasForeignCallouts(shape)) return true;
	if (visioDataGraphicParts(page).get(shape.id)?.length) return false;
	if (visioUserCell(shape, VISIO_DG_DISPLAY_ROW) !== undefined) return false;
	return (
		(shape.kind === 'shape' || shape.kind === 'group') &&
		!shape.lineEnds &&
		!shape.structure &&
		(shape.geometry.length > 0 || shape.children.length > 0)
	);
}

const nativeSpec = (config: VisioDataGraphicConfig): VisioDataGraphicItemSpec => ({
	kind: config.kind,
	field: config.field,
	...(config.position ? { position: config.position as VisioDataGraphicPosition } : {}),
	...(config.design ? { design: config.design } : {}),
	...(config.min === undefined ? {} : { min: config.min }),
	...(config.max === undefined ? {} : { max: config.max }),
});

/** The edit that makes `items` the shape's whole data graphic. */
export const visioSetNativeGraphicEdit = (
	page: VisioPage,
	ownerId: string,
	items: readonly VisioDataGraphicConfig[],
): VisioEdit => ({
	type: 'set-data-graphic',
	pageId: page.id,
	shapeId: ownerId,
	items: items.map(nativeSpec),
});
