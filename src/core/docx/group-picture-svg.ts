// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// A picture inside a drawing group or canvas as SVG: its visible crop of the bitmap, turned,
// flipped and bordered in its box. Its `<image>` names the package part (`docx-part:`), which
// Print Layout, the editor and PDF export resolve to the picture's bytes.
import { drawingPathData } from '../drawingml/path-data';
import type { DrawingPath } from '../drawingml/types';
import { appendSvg, type createSvg } from '../drawingml/svg-elements';
import { imageRectFromCrop } from '../geometry/picture-crop';
import { appendPictureBorder, shapePathData } from './picture-frame-svg';
import { resolvePictureLook } from './picture-look';
import { pictureTile } from './shape-limits';
import type { GroupPicture } from './shape-model';
import type { ThemeCatalog } from './theme-model';

type SVGNode = ReturnType<typeof createSvg>;

const round = (value: number) => Math.round(value * 100) / 100;

/**
 * The `href` a grouped picture's `<image>` carries: its package part, which Print Layout, the
 * editor and the PDF export resolve to the picture's bytes (`docxPartHref`).
 */
export const DOCX_PART_HREF = 'docx-part:';

/** The package part a grouped picture's `href` names, or undefined for any other address. */
export function docxPartOfHref(href: string): string | undefined {
	return href.startsWith(DOCX_PART_HREF) ? href.slice(DOCX_PART_HREF.length) : undefined;
}

/** The picture is drawn once for each. */
const MAX_FILL_PATHS = 64;
/** Farther out than any page: a browser draws nothing of a path with such a point. */
const MAX_COORDINATE = 1_000_000;

/** The outlines that can be drawn. They can come from a co-author, so nothing about them is sure. */
function fillPathData(paths: unknown, w: number, h: number): string[] {
	if (!Array.isArray(paths)) return [];
	return (paths as DrawingPath[]).slice(0, MAX_FILL_PATHS).flatMap((path) => {
		try {
			const data = drawingPathData(path, w, h);
			const numbers = data.match(/NaN|Infinity|-?[\d.]+(?:e[-+]?\d+)?/gi) ?? [];
			return numbers.length && numbers.every((item) => Math.abs(Number(item)) <= MAX_COORDINATE)
				? [data]
				: [];
		} catch {
			return [];
		}
	});
}

/** A picture inside a group: its visible crop of the bitmap, turned and bordered in its box. */
export function appendGroupPicture(
	parent: SVGNode,
	picture: GroupPicture,
	w: number,
	h: number,
	defs: SVGNode,
	idPrefix: string,
	theme: ThemeCatalog | undefined,
): void {
	const turn = picture.transform;
	const transform = [
		turn?.rotation ? `rotate(${Number(turn.rotation)} ${round(w / 2)} ${round(h / 2)})` : '',
		turn?.flipH || turn?.flipV
			? `translate(${turn.flipH ? w : 0} ${turn.flipV ? h : 0}) scale(${turn.flipH ? -1 : 1} ${turn.flipV ? -1 : 1})`
			: '',
	]
		.filter(Boolean)
		.join(' ');
	const group = appendSvg(parent, 'g', transform ? { transform } : {});
	const image = imageRectFromCrop(
		{ x: 0, y: 0, width: w, height: h },
		{ cropLeft: 0, cropTop: 0, cropRight: 0, cropBottom: 0, ...picture.pictureFill?.crop },
	);
	// Each path is filled by itself with the even-odd rule, as the shape's own outline is: the picture
	// once per path, as the PDF export takes one path in a clip.
	const outlines = fillPathData(picture.fillPaths, w, h);
	const tile = picture.tile && pictureTile(picture.tile);
	if (tile) {
		const id = `${idPrefix}-tile`;
		const pattern = appendSvg(defs, 'pattern', {
			id,
			width: tile.widthPx,
			height: tile.heightPx,
			patternUnits: 'userSpaceOnUse',
			patternTransform: `translate(${round(tile.xPx)} ${round(tile.yPx)})`,
			'data-office-pattern': 'image',
		});
		appendSvg(pattern, 'image', {
			href: `${DOCX_PART_HREF}${picture.partName}`,
			width: tile.widthPx,
			height: tile.heightPx,
			preserveAspectRatio: 'none',
		});
		for (const d of outlines.length ? outlines : [shapePathData(picture.geometry, w, h)])
			appendSvg(group, 'path', { d, fill: `url(#${id})`, 'fill-rule': 'evenodd' });
		return;
	}
	(outlines.length ? outlines : [undefined]).forEach((d, index) => {
		const id = `${idPrefix}-clip-${index}`;
		appendSvg(
			appendSvg(defs, 'clipPath', { id }),
			'path',
			d ? { d, 'clip-rule': 'evenodd' } : { d: shapePathData(picture.geometry, w, h) },
		);
		appendSvg(appendSvg(group, 'g', { 'clip-path': `url(#${id})` }), 'image', {
			href: `${DOCX_PART_HREF}${picture.partName}`,
			x: round(image.x),
			y: round(image.y),
			width: round(image.width),
			height: round(image.height),
			preserveAspectRatio: 'none',
			...(picture.altText && !index ? { 'aria-label': picture.altText } : {}),
		});
	});
	const outline =
		picture.outline && resolvePictureLook({ outline: picture.outline }, theme)?.outline;
	if (outline) appendPictureBorder(group, outline, picture.geometry, w, h);
}
