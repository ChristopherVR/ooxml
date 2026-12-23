import { loadedXlsxGeometryKit } from '../geometry-engine';
import type { ImageObject } from '../model';

/**
 * The picture's preset outline in grid pixels. Rectangles use the normal box painter, and so does a
 * shaped picture met before the shape geometry has loaded (`onXlsxGeometryEngine` repaints).
 */
export function pictureFramePath(
	picture: ImageObject,
	width: number,
	height: number,
): string | undefined {
	if (!picture.geometry || picture.geometry === 'rect') return undefined;
	return (
		loadedXlsxGeometryKit()
			?.evaluatePresetShape(picture.geometry, width, height, picture.adjustments)
			?.paths.map(({ d }) => d)
			.join(' ') || undefined
	);
}

/** An authored empty effect list overrides the theme. Ordinary pictures stay on
 * the lightweight image path, without downloading the SVG paint engine. */
export function pictureNeedsStyleSvg(picture: ImageObject): boolean {
	return !!(
		picture.frameEffects?.some((effect) => effect.kind !== 'outerShadow') ||
		(picture.line?.compound && picture.line.compound !== 'sng') ||
		(!picture.line?.compound && picture.style?.line?.idx) ||
		(!picture.hasExplicitEffects && picture.style?.effect?.idx)
	);
}
