// Loads the shape effect and fill painters (`shape-paint-kit.ts`) the first time a shape is
// drawn. Until then a shape is drawn with solid fills and no effects; `onXlsxShapePaintEngine`
// tells the view to paint again, and the PDF export waits for the load before it paints.
import { engine } from '../engine-registry';
import { shapePaintEngineState } from '../engine-state';
import type { Workbook } from '../model';
import type { XlsxShapePaintKit } from './shape-paint-kit';

const shapePaintEngine = engine(
	shapePaintEngineState,
	() => import('./shape-paint-kit').then(({ XLSX_SHAPE_PAINT_KIT }) => XLSX_SHAPE_PAINT_KIT),
	'The Excel shape painters have not loaded (await loadXlsxShapePaintEngine()).',
);

/** Loads the shape painters once; a failed load is retried by the next call. */
export const loadXlsxShapePaintEngine: () => Promise<void> = shapePaintEngine.load;

/** Calls `listener` once the shape painters have loaded; returns the unsubscribe function. */
export const onXlsxShapePaintEngine: (listener: () => void) => () => void = shapePaintEngine.on;

/** The shape painters when they have loaded, else undefined (and the load is started). */
export const loadedXlsxShapePaintKit: () => XlsxShapePaintKit | undefined = shapePaintEngine.loaded;

/** The shape painters; whoever read or drew WordArt made in Excel has loaded them. */
export const xlsxShapePaintKit: () => XlsxShapePaintKit = shapePaintEngine.kit;

/** Loads the shape painters for a workbook with WordArt made in Excel, which they also edit. */
export async function prepareXlsxWordArt({ sheets }: Pick<Workbook, 'sheets'>): Promise<void> {
	const used = sheets.some((sheet) =>
		sheet.drawings.some(
			(drawing) => drawing.kind === 'unsupported' && drawing.shape?.officeWordArt,
		),
	);
	if (used) await shapePaintEngine.load();
}

/** The shape painters when they have loaded, else undefined; never starts the load. */
export const currentXlsxShapePaintKit = (): XlsxShapePaintKit | undefined =>
	shapePaintEngineState.kit;
