// Inserting pictures: a new media part in the workbook's package and the image drawing object.
import type { DrawingAnchor, ImageObject } from '../model';
import { newMediaPart } from '../media-part';
import { type EditContext, sheetAt } from './context';

export { IMAGE_EXTENSIONS, newMediaPart, PICTURE_TYPES } from '../media-part';

/**
 * Inserts a picture. Its bytes are stored in the workbook's package (created when the workbook
 * has none) under a new media part, which the writer copies on save. Returns the image.
 */
export function addImage(
	ctx: EditContext,
	s: number,
	bytes: Uint8Array,
	contentType: string,
	anchor: DrawingAnchor,
	name?: string,
	svg?: Uint8Array,
): ImageObject {
	sheetAt(ctx.workbook, s);
	if (!contentType.startsWith('image/')) throw new Error(`Not an image type: ${contentType}`);
	if (svg && contentType === 'image/svg+xml')
		throw new Error('An SVG original needs a raster picture fallback.');
	return ctx.run(
		'Insert picture',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => structuredClone(storeImage(ctx, s, bytes, contentType, anchor, name, svg)),
		{ sheet: s },
	);
}

/** Stores a picture and puts it on the sheet, within an edit. */
export function storeImage(
	{ workbook }: EditContext,
	s: number,
	bytes: Uint8Array,
	contentType: string,
	anchor: DrawingAnchor,
	name?: string,
	svg?: Uint8Array,
): ImageObject {
	const partName = newMediaPart(workbook, contentType);
	const svgPartName = svg ? newMediaPart(workbook, 'image/svg+xml') : undefined;
	workbook.source ??= { parts: new Map() };
	workbook.source.parts.set(partName, bytes.slice());
	if (svgPartName && svg) workbook.source.parts.set(svgPartName, svg.slice());
	const image: ImageObject = {
		kind: 'image',
		anchor: structuredClone(anchor),
		partName,
		contentType,
	};
	if (name) image.name = name;
	if (svgPartName) image.svgPartName = svgPartName;
	sheetAt(workbook, s).drawings.push(image);
	return image;
}
