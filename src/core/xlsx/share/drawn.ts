// The list of a shared workbook that each kind of drawing is in. A leaf module, for the workbook
// entry and the collaboration binding.
import type { DrawingObject } from '../model';

/** The lists whose readers and writers belong to the workbook entry (`kit.ts`). */
export const KIT_LISTS = ['shapes', 'controls', 'diagrams', 'objects', 'models'] as const;
export type KitList = (typeof KIT_LISTS)[number];

/** The lists of files in one limit: what does not fit beside the first is of the second. */
export const FILE_LISTS = ['objects', 'models'] as const;

export type DrawnList = KitList | 'charts' | 'ink' | 'pictures' | 'slicers';

export const DRAWN_LISTS: Partial<Record<DrawingObject['kind'], DrawnList>> = {
	chart: 'charts',
	embeddedObject: 'objects',
	formControl: 'controls',
	image: 'pictures',
	ink: 'ink',
	model3d: 'models',
	slicer: 'slicers',
	smartArt: 'diagrams',
	timeline: 'slicers',
	unsupported: 'shapes',
};
