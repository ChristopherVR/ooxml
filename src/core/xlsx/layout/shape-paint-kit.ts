// The painters of shape effects (glow, soft edges, inner shadow, reflection) and of gradient,
// pattern and picture fills, and what draws and edits WordArt made in Excel. Loaded on demand by `shape-paint-engine.ts`, only where shapes are
// drawn or a workbook has such WordArt: any other that is read, edited or saved without being shown
// never downloads them.
import { registerEngineKit } from '../engine-registry';
import { shapePaintEngineState } from '../engine-state';
import { patchOfficeWordArt } from '../edit/office-word-art';
import { officeWordArtPaint } from './office-word-art-view';
import { paintShapeEffects } from './shape-effects';
import { shapeGradientPaint } from './shape-gradient';
import { shapePatternPaint } from './shape-pattern';
import { shapePicturePaint } from './shape-picture-fill';
import { pictureStyleSvg } from './picture-style';
import { shapeSolid } from './shape-solid';

export const XLSX_SHAPE_PAINT_KIT = {
	paintShapeEffects,
	officeWordArtPaint,
	patchOfficeWordArt,
	pictureStyleSvg,
	shapeSolid,
	shapeGradientPaint,
	shapePatternPaint,
	shapePicturePaint,
};

export type XlsxShapePaintKit = typeof XLSX_SHAPE_PAINT_KIT;

registerEngineKit(shapePaintEngineState, XLSX_SHAPE_PAINT_KIT);
