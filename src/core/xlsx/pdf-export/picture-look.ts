// The frame of a worksheet picture in the PDF export: the shape it is cropped to, its border and
// what lies under it (outer shadow and glow), placed as the grid places them. The shadow and glow
// follow the frame, so they are left out for a picture that can be seen through.
import { resolveDrawingColor } from '../../drawingml/drawing-color';
import { resolveDrawingOuterShadow } from '../../drawingml/drawing-shadow';
import {
	drawBlurredSilhouette,
	parseColor,
	parsePath,
	pathOperators,
	type PathSegment,
	type PdfVectorPage,
	type SilhouettePart,
} from '../../pdf/write';
import { EMU_PER_PIXEL } from '../../units/constants';
import { drawingSchemeColors } from '../drawing-theme';
import { pictureFramePath, pictureNeedsStyleSvg } from '../layout/picture-frame';
import { pictureBorderStrands } from '../layout/picture-style';
import { shapeEffects, shapeStroke } from '../layout/shape-paint';
import type { ImageObject, ThemePalette } from '../model';

export interface WorksheetPictureLook {
	/** The outline the picture is clipped to, or undefined for its box. */
	clip: readonly PathSegment[] | undefined;
	/** Painted before and after the picture, in its own box. */
	under: (page: PdfVectorPage) => void;
	over: (page: PdfVectorPage) => void;
	/** Some of the look is not drawn. */
	left: boolean;
}

function moved(segments: readonly PathSegment[], by: number): PathSegment[] {
	return segments.map((segment): PathSegment => {
		if (segment.t === 'Z') return segment;
		const end = { x: segment.x + by, y: segment.y + by };
		return segment.t === 'C'
			? {
					t: 'C',
					x1: segment.x1 + by,
					y1: segment.y1 + by,
					x2: segment.x2 + by,
					y2: segment.y2 + by,
					...end,
				}
			: { t: segment.t, ...end };
	});
}

/** The frame grown by `offset` on every side, as the grid evaluates it. */
function framePath(picture: ImageObject, box: { w: number; h: number }, offset = 0): PathSegment[] {
	const w = Math.max(0, box.w + offset * 2);
	const h = Math.max(0, box.h + offset * 2);
	const path = pictureFramePath(picture, w, h);
	const segments = (path && parsePath(path)) || parsePath(`M0 0H${w}V${h}H0Z`) || [];
	return offset ? moved(segments, -offset) : segments;
}

const bevelled = (type: string | undefined) => type !== undefined && type !== 'none';

/** Whether a camera sees its object from anywhere but the front. */
export const turnsCamera = (scene: ImageObject['scene3d']): boolean =>
	!!scene &&
	(!!(scene.cameraRotX || scene.cameraRotY || scene.cameraRotZ) ||
		(scene.cameraPreset ?? 'orthographicFront') !== 'orthographicFront');

/** Whether the picture has 3-D that shows; a face-on camera without a bevel does not. */
function shows3d({ scene3d, shape3d }: ImageObject): boolean {
	return (
		turnsCamera(scene3d) || bevelled(shape3d?.bevelTopType) || bevelled(shape3d?.bevelBottomType)
	);
}

export function worksheetPictureLook(
	picture: ImageObject,
	box: { w: number; h: number },
	theme: ThemePalette | undefined,
	seeThrough: boolean,
): WorksheetPictureLook {
	const pen = shapeStroke(picture, 1, theme);
	const ink = parseColor(pen.stroke);
	const styled = pictureNeedsStyleSvg(picture);
	const shaped = pictureFramePath(picture, box.w, box.h) !== undefined;
	const lineFill = picture.line?.fill?.kind;
	let left =
		shows3d(picture) ||
		!!picture.effectDag ||
		(!ink && !!lineFill && lineFill !== 'none') ||
		// A shape without a preset outline here is drawn as its box.
		(!shaped && !!picture.geometry && picture.geometry !== 'rect');

	// A styled border lies outside the picture, a plain one along its shape or inside its box.
	const strands = !ink
		? []
		: styled
			? pictureBorderStrands(pen)
			: [{ width: pen.width, offset: shaped ? 0 : -pen.width / 2 }];
	const borders = strands.map(({ width, offset }) => ({
		width,
		segments: framePath(picture, box, offset),
	}));
	const dash = (pen.dash ?? '')
		.split(/[\s,]+/)
		.filter(Boolean)
		.map(Number)
		.filter((value) => Number.isFinite(value) && value >= 0);

	const scheme = drawingSchemeColors(theme);
	const colors = { scheme: (name: string) => scheme[name] };
	const outline: SilhouettePart = { segments: framePath(picture, box), fill: 'nonzero' };
	const halos: ((page: PdfVectorPage) => void)[] = [];
	const effects = shapeEffects(
		{
			...(picture.style && { style: picture.style }),
			...(picture.frameEffects && { effects: picture.frameEffects }),
			...(picture.shadow && { shadow: picture.shadow }),
			...(picture.hasExplicitEffects && { hasExplicitEffects: true }),
		},
		theme,
	);
	for (const effect of effects) {
		const halo = effect.kind === 'outerShadow' || effect.kind === 'glow';
		if (!halo || seeThrough) {
			left = true;
			continue;
		}
		if (effect.kind === 'outerShadow') {
			const shadow = resolveDrawingOuterShadow(effect, colors);
			const color = shadow && parseColor(shadow.color);
			if (!shadow || !color) {
				left = true;
				continue;
			}
			// A border along the shape reaches outside it and casts the shadow too.
			const cast: SilhouettePart = {
				...outline,
				...(ink && shaped && !styled && { stroke: pen.width }),
				matrix: [1, 0, 0, 1, shadow.dx, shadow.dy],
			};
			halos.push((page) => {
				drawBlurredSilhouette(page, [cast], shadow.blur / 2, color, shadow.opacity);
			});
			continue;
		}
		const resolved = effect.color && resolveDrawingColor(effect.color, colors);
		const color = resolved && parseColor(resolved.hex);
		const radius = (effect.radiusEmu ?? 0) / EMU_PER_PIXEL;
		if (!color || !(radius > 0) || !Number.isFinite(radius)) {
			left = true;
			continue;
		}
		// Half the radius on each side, blurred to fade out, as the shared SVG filter draws it.
		const grown: SilhouettePart = { ...outline, stroke: radius };
		halos.push((page) => {
			drawBlurredSilhouette(page, [grown], radius / 3, color, resolved.alpha);
		});
	}
	return {
		clip: shaped ? outline.segments : undefined,
		left,
		under(page) {
			// The first effect lies closest to the picture.
			for (const halo of [...halos].reverse()) halo(page);
		},
		over(page) {
			if (!ink) return;
			page.save();
			if (ink.a < 1) page.alpha(1, ink.a);
			page.strokeColor(ink.r, ink.g, ink.b);
			for (const { width, segments } of borders) {
				page.lineStyle(width, 0, 0, dash);
				for (const operator of pathOperators(segments)) page.op(operator);
				page.op('S');
			}
			page.restore();
		},
	};
}
