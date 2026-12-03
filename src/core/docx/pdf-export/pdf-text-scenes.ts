import type { TextRun } from '../model';
import { drawBlurredSilhouette } from '../../pdf/write/pdf-blur-mask';
import type { PdfEmbeddedFont } from '../../pdf/write/pdf-embedded-font';
import { runOutlines } from '../../pdf/write/pdf-glyph-outlines';
import type { PdfTextSpacing, PdfVectorPage } from '../../pdf/write/pdf-vector';
import { cssRgba } from './pdf-css-color';

// The native Word PDF of tdf164905 uses approximately 200 samples per inch for these runs.
const SCENE_PIXEL_PX = 96 / 200;

interface SceneText {
	font: PdfEmbeddedFont;
	size: number;
	x: number;
	y: number;
	text: string;
	spacing: PdfTextSpacing;
	color?: string | undefined;
	stroke: number;
}

/** A front-facing scene without bevel, extrusion, contour or camera rotation. */
export function paintFlatTextScene(
	page: PdfVectorPage,
	effect: NonNullable<TextRun['textScene3d']>,
	run: SceneText,
): boolean {
	const { scene, shape } = effect;
	if (
		shape?.extrusionHeight ||
		shape?.contourWidth ||
		shape?.z ||
		shape?.bevelTopWidth ||
		shape?.bevelTopHeight ||
		shape?.bevelBottomWidth ||
		shape?.bevelBottomHeight ||
		(shape?.presetMaterial && shape.presetMaterial !== 'none') ||
		scene.cameraPreset !== 'orthographicFront' ||
		scene.cameraRotX ||
		scene.cameraRotY ||
		scene.cameraRotZ ||
		(scene.cameraZoom !== undefined && scene.cameraZoom !== 1)
	)
		return false;
	const { font, size, x, y, text, spacing, stroke } = run;
	const color = cssRgba(run.color ?? '#000000') ?? { r: 0, g: 0, b: 0, a: 1 };
	const segments = runOutlines(font, size, x, y, text, spacing);
	return drawBlurredSilhouette(
		page,
		[{ segments, fill: 'nonzero', ...(stroke && { stroke }) }],
		0,
		color,
		color.a,
		{ minimumPixelSize: SCENE_PIXEL_PX, leadingPadding: [SCENE_PIXEL_PX, SCENE_PIXEL_PX * 0.75] },
	);
}
