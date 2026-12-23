// Inserting pictures: a new media part in the workbook's package and the image drawing object.
import type { DrawingAnchor, ImageObject } from '../model';
import { newMediaPart } from '../media-part';
import { type EditContext, sheetAt } from './context';

export { IMAGE_EXTENSIONS, newMediaPart } from '../media-part';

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
	const { workbook } = ctx;
	const sheet = sheetAt(workbook, s);
	if (!contentType.startsWith('image/')) throw new Error(`Not an image type: ${contentType}`);
	if (svg && contentType === 'image/svg+xml')
		throw new Error('An SVG original needs a raster picture fallback.');
	const partName = newMediaPart(workbook, contentType);
	const svgPartName = svg ? newMediaPart(workbook, 'image/svg+xml') : undefined;
	return ctx.run(
		'Insert picture',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => {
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
			sheet.drawings.push(image);
			return structuredClone(image);
		},
		{ sheet: s },
	);
}
