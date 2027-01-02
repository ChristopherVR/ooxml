// The list of a shared workbook that each drawing is in. A leaf module, for the workbook entry and
// the collaboration binding.
import type { DrawingObject } from '../model';

/** The lists whose readers and writers belong to the workbook entry (`kit.ts`). */
export const KIT_LISTS = [
	'shapes',
	'controls',
	'diagrams',
	'objects',
	'models',
	'linked',
	'chartex',
] as const;
export type KitList = (typeof KIT_LISTS)[number];

/** Those of them whose code loads with the first of their drawings (`late.ts`). */
export const LATE_LISTS = ['models', 'linked', 'chartex'] as const;
export type LateList = (typeof LATE_LISTS)[number];

/** The lists of files in one limit: what does not fit beside the first is of the second. */
export const FILE_LISTS = ['objects', 'models'] as const;

export type DrawnList = KitList | 'charts' | 'ink' | 'pictures' | 'slicers';

const LIST_OF: Record<Exclude<DrawingObject['kind'], 'unsupported'>, DrawnList> = {
	chart: 'charts',
	embeddedObject: 'objects',
	formControl: 'controls',
	image: 'pictures',
	ink: 'ink',
	model3d: 'models',
	slicer: 'slicers',
	smartArt: 'diagrams',
	timeline: 'slicers',
};

/** The list a drawing would be in if the room can carry it. */
export function drawnListOf(drawing: DrawingObject): DrawnList | undefined {
	if (drawing.kind !== 'unsupported') return LIST_OF[drawing.kind];
	if (drawing.shape) return 'shapes';
	if (drawing.linkedPicture) return 'linked';
	return drawing.chartExSpace ? 'chartex' : undefined;
}

const DRAWN: ReadonlySet<string> = new Set([...KIT_LISTS, ...Object.values(LIST_OF)]);
/** Whether a list is one of drawings. */
export const isDrawnList = (list: string): boolean => DRAWN.has(list);
