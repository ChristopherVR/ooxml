import type { Workbook } from '../model';
import type { SaveXlsxOptions } from './save';

/** The bytes of the workbook's VBA project as loaded, if it has one. Never parsed or run here. */
export function workbookVbaProject(workbook: Workbook): Uint8Array | undefined {
	const name = workbook.vba?.partName;
	return name ? workbook.source?.parts.get(name) : undefined;
}

/**
 * The extension `saveXlsx(workbook, options)` writes: `xlsm` when the saved workbook carries a
 * VBA project (a workbook loaded as macro-enabled keeps its project; `vbaProject` bytes add one),
 * else `xlsx`. Templates and add-ins are saved as workbooks.
 */
export function xlsxSaveExtension(
	workbook: Workbook,
	options: SaveXlsxOptions = {},
): 'xlsx' | 'xlsm' {
	if (options.vbaProject !== undefined) return options.vbaProject ? 'xlsm' : 'xlsx';
	return workbook.format === 'xlsm' && workbook.vba?.hasProject === true ? 'xlsm' : 'xlsx';
}
