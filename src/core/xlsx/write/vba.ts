import type { Workbook } from '../model';
import type { SaveXlsxOptions } from './save';

/** The bytes of the workbook's VBA project as loaded, if it has one. Never parsed or run here. */
export function workbookVbaProject(workbook: Workbook): Uint8Array | undefined {
	const name = workbook.vba?.partName;
	return name ? workbook.source?.parts.get(name) : undefined;
}

/**
 * The extension `saveXlsx(workbook, options)` writes, from the same decision the save takes:
 * `xlsm` when the saved workbook keeps macros (its trusted project, `vbaProject` bytes, or macro
 * sheets of a workbook that was macro-enabled), else `xlsx`. Templates and add-ins are saved as
 * workbooks.
 */
export function xlsxSaveExtension(
	workbook: Workbook,
	options: SaveXlsxOptions = {},
): 'xlsx' | 'xlsm' {
	const vba = workbook.vba;
	const project = options.vbaProject === undefined ? vba?.trusted === true : !!options.vbaProject;
	return project || (vba?.macroEnabled === true && vba.macroSheets) ? 'xlsm' : 'xlsx';
}
