// What a shared workbook needs to carry drawings beyond its lists of plain items: the readers and
// writers of shapes belong to the workbook entry, so a collaboration binding, which loads apart,
// takes them from the engine state the first edit session fills.
import type { PartSpec } from '../collab/keyed';
import { drawingShareState } from './state';
import { registerEngineKit } from '../engine-registry';
import type { DrawingObject, Worksheet } from '../model';
import { chartExSpec, pendingChartEx } from './chart-ex-share';
import { controlSpec, isControl } from './control-share';
import { diagramSpec, isDiagram, pendingDiagrams } from './diagram-share';
import type { AssetCodecs } from './asset-share';
import { drawnListOf, type KitList } from './drawn';
import { linkedSpec } from './linked-share';
import { modelSpec } from './model-share';
import type { ShapeCodecs } from './shape-node';
import { isObjectDrawing, objectSpec } from './object-share';
import { missingFits, placedStore } from './placed-store';
import { isShapeDrawing, settleTurns, shapeSpec } from './shape-share';
import { applyLook, noteLook, startLook, writeLook } from './look';
import { applyNamedStyles, writeNamedStyles } from './named-styles';
import { applyStack, canGroup, type StackHost, writeStack } from './stack';

/** One list of drawings: which are in it, and how a room carries them. */
export interface DrawingList {
	is: (drawing: DrawingObject) => boolean;
	spec: (codecs: ShapeCodecs & AssetCodecs) => PartSpec<DrawingObject>;
}

const list = <T extends DrawingObject>(
	is: (drawing: DrawingObject) => boolean,
	spec: (codecs: ShapeCodecs & AssetCodecs) => PartSpec<T>,
): DrawingList => ({ is, spec: spec as unknown as DrawingList['spec'] });
const isIn = (name: KitList) => (drawing: DrawingObject) => drawnListOf(drawing) === name;

const LISTS: Record<KitList, DrawingList> = {
	shapes: list(isShapeDrawing, shapeSpec),
	controls: list(isControl, controlSpec),
	diagrams: list(isDiagram, diagramSpec),
	objects: list(isObjectDrawing, objectSpec),
	models: list(isIn('models'), modelSpec),
	linked: list(isIn('linked'), linkedSpec),
	chartex: list(isIn('chartex'), chartExSpec),
};

/**
 * What is loading before the entries of a list can be read, after which the room is read again. Only
 * a drawing of someone else waits: with one of its own, a workbook has its definitions or the engine.
 */
const PENDING: Partial<Record<KitList, () => Promise<boolean> | undefined>> = {
	diagrams: pendingDiagrams,
	chartex: pendingChartEx,
};

const DRAWING_SHARE_KIT = {
	lists: LISTS,
	/** Ends what was read of the drawings of a sheet, once its rows and columns are known. */
	settle: (sheet: Worksheet, host: StackHost): boolean => {
		const turned = settleTurns(sheet);
		return applyStack(sheet, host) || turned;
	},
	applyLook,
	applyNamedStyles,
	canGroup,
	noteLook,
	missingFits,
	pending: (list: string) => PENDING[list as KitList]?.(),
	placedStore,
	startLook,
	writeLook,
	writeNamedStyles,
	writeStack,
};

export type DrawingShareKit = typeof DRAWING_SHARE_KIT;

export const registerDrawingShare = (): void =>
	registerEngineKit(drawingShareState, DRAWING_SHARE_KIT);
