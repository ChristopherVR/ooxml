// What a shared workbook needs to carry drawings beyond its lists of plain items: the readers and
// writers of shapes belong to the workbook entry, so a collaboration binding, which loads apart,
// takes them from the engine state the first edit session fills.
import { drawingShareState } from '../engine-state';
import { registerEngineKit } from '../engine-registry';
import { isShapeDrawing, shapeSpec } from './shape-share';

const DRAWING_SHARE_KIT = { isShapeDrawing, shapeSpec };

export type DrawingShareKit = typeof DRAWING_SHARE_KIT;

export const registerDrawingShare = (): void =>
	registerEngineKit(drawingShareState, DRAWING_SHARE_KIT);
