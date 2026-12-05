import type { Workbook } from '../model';
import type { SaveXlsxOptions } from './save';

export type { SaveXlsxOptions } from './save';
export { workbookVbaProject, xlsxSaveExtension } from './vba';

/**
 * Writes the workbook as an `.xlsx` (or `.xlsm` when it was loaded with VBA). Workbook, sheet,
 * style, string, table, comment and property parts are regenerated from the model; every
 * other part of the source package that is still referenced is copied unchanged.
 * `options.vbaProject` replaces, adds or removes the VBA project (see `SaveXlsxOptions`).
 *
 * The package writer (`./save`) downloads on the first save, so an entry that only reads, edits
 * or paints a workbook does not carry it.
 */
export async function saveXlsx(
	workbook: Workbook,
	options: SaveXlsxOptions = {},
): Promise<Uint8Array> {
	return (await import('./save')).saveXlsx(workbook, options);
}
