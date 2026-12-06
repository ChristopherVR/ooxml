// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// A picture's frame as SVG for Print Layout and the editor: its outline shape filled with the
// picture, its border stroked outside its edges (as Word draws it), and its shadow, glow, soft edge
// and reflection through the shared DrawingML effect filter and reflection painters. The picture
// itself is the paint `url(#<id>-picture)`, which the UI defines from the picture's bytes, crop and
// colour effects (`picture-view.ts`).
import { appendShapeEffectFilter } from '../drawingml/shape-effect-filter';
import { appendShapeReflection } from '../drawingml/shape-reflection';
import { appendSvg, createSvg, setSvgAttributes } from '../drawingml/svg-elements';
import type { DrawingEffectList } from '../drawingml/effect-model';
import { evaluatePresetShape } from '../geometry/preset-shape-evaluator';
import { buildXml } from '../xml/index';
import { diagramColorTheme } from './diagram-theme';
import type { InlineImage } from './inline-model';
import { resolvePictureLook, type PictureLook } from './picture-look';
import type { ThemeCatalog } from './theme-model';

const round = (value: number) => Math.round(value * 100) / 100;

/** The effects a picture frame paints; colour effects stay with the picture's fill. */
const FRAME_EFFECTS = new Set(['outerShadow', 'innerShadow', 'glow', 'softEdge', 'reflection']);

/** A picture's outline shape as path data at the given size, or a rectangle. */
export function shapePathData(
	geometry: InlineImage['geometry'],
	width: number,
	height: number,
): string {
	const shape =
		geometry && evaluatePresetShape(geometry.preset, width, height, geometry.adjustments);
	const data = shape?.paths.map((path) => path.d).join(' ');
	return data || `M0 0H${round(width)}V${round(height)}H0Z`;
}

/**
 * Strokes a picture's border outside its edges, as Word does: the outline shape grown by the
 * border's width, centred on the picture.
 */
export function appendPictureBorder(
	parent: Parameters<typeof appendSvg>[0],
	outline: NonNullable<PictureLook['outline']>,
	geometry: InlineImage['geometry'],
	width: number,
	height: number,
): void {
	const grown = outline.widthPx;
	appendSvg(parent, 'path', {
		d: shapePathData(geometry, width + grown, height + grown),
		transform: `translate(${round(-grown / 2)} ${round(-grown / 2)})`,
		fill: 'none',
		stroke: outline.hex,
		...(outline.alpha < 1 ? { 'stroke-opacity': round(outline.alpha) } : {}),
		'stroke-width': round(outline.widthPx),
		'stroke-linejoin': outline.join,
		...(outline.dash ? { 'stroke-dasharray': outline.dash } : {}),
	});
}

/** The paint id a frame's picture fill refers to. */
export const pictureFramePaintId = (idPrefix: string): string => `${idPrefix}-picture`;

/**
 * The picture's frame as SVG markup at its size, or undefined when it has no border, outline
 * shape or frame effect (a plain picture is drawn as it is). The SVG overflows its box: a border,
 * glow, shadow and reflection are drawn outside it.
 */
export function pictureFrameSvg(
	image: Pick<
		InlineImage,
		'outline' | 'geometry' | 'effects' | 'widthPx' | 'heightPx' | 'picture3d'
	>,
	theme: ThemeCatalog | undefined,
	idPrefix: string,
): string | undefined {
	const effects: DrawingEffectList | undefined = image.effects && {
		...image.effects,
		effects: image.effects.effects.filter((effect) => FRAME_EFFECTS.has(effect.kind)),
	};
	const outline = image.outline && resolvePictureLook({ outline: image.outline }, theme)?.outline;
	if (!outline && !image.geometry && !effects?.effects.length && !image.picture3d) return undefined;
	const width = Math.max(1, image.widthPx);
	const height = Math.max(1, image.heightPx);
	const svg = createSvg();
	setSvgAttributes(svg, {
		width: round(width),
		height: round(height),
		viewBox: `0 0 ${round(width)} ${round(height)}`,
		style: 'overflow:visible',
		'aria-hidden': 'true',
	});
	const defs = appendSvg(svg, 'defs');
	const filterId = `${idPrefix}-effects`;
	const filtered = appendShapeEffectFilter(defs, filterId, effects, diagramColorTheme(theme));
	const group = appendSvg(svg, 'g', filtered ? { filter: `url(#${filterId})` } : {});
	appendSvg(group, 'path', {
		d: shapePathData(image.geometry, width, height),
		fill: `url(#${pictureFramePaintId(idPrefix)})`,
		'data-picture-fill': '',
	});
	if (outline) appendPictureBorder(group, outline, image.geometry, width, height);
	const reflection = effects?.effects.find((effect) => effect.kind === 'reflection');
	if (reflection)
		appendShapeReflection(defs, group, `${idPrefix}-reflection`, width, height, reflection);
	return buildXml(svg);
}

/** The id prefix of a layout picture frame; Print Layout renames it per picture. */
export const PICTURE_FRAME_ID = 'docx-picture-frame';

/**
 * The `look` (for PDF export) and `frameSvg` (for Print Layout) a picture's layout object carries;
 * nothing for charts, shapes and placeholders.
 */
export function pictureLookPaint(
	image: InlineImage,
	theme?: ThemeCatalog,
): { look?: PictureLook; frameSvg?: string; picture3d?: InlineImage['picture3d'] } {
	if (!image.partName || image.unsupported || image.chart || image.shape) return {};
	const look = resolvePictureLook(image, theme);
	const frameSvg = pictureFrameSvg(image, theme, PICTURE_FRAME_ID);
	return {
		...(look ? { look } : {}),
		...(frameSvg ? { frameSvg } : {}),
		...(frameSvg && image.picture3d ? { picture3d: image.picture3d } : {}),
	};
}
