// `loadWorkbook` and `saveWorkbook` call the OpenDocument Spreadsheet reader and writer through
// the `ooxml-core/xlsx/ods` entry, loaded on first use and external to this bundle, so opening or
// saving an .xlsx never downloads it (see `xlsx/ods/index.ts`).
import type { Workbook } from '../model';
import type { XlsxLoadLimits } from '../read/limits';
import type { SaveOdsOptions } from '../ods/write';

/** Reads an .ods package, or a flat .fods document. */
export async function loadOdsWorkbook(
	bytes: Uint8Array,
	flat: boolean,
	limits?: XlsxLoadLimits,
): Promise<Workbook> {
	const ods = await import('ooxml-core/xlsx/ods');
	return flat ? ods.loadFlatOds(bytes, limits) : ods.loadOds(bytes, limits);
}

/** Serializes a workbook as an .ods package. */
export async function saveOdsWorkbook(
	workbook: Workbook,
	options?: SaveOdsOptions,
): Promise<Uint8Array> {
	const ods = await import('ooxml-core/xlsx/ods');
	return ods.saveOds(workbook, options);
}
