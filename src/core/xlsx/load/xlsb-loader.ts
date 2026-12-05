// `loadWorkbook` reads an Excel Binary Workbook through the `ooxml-core/xlsx/xlsb` entry, loaded
// on first use and external to this bundle, so opening any other file never downloads it (see
// `xlsx/xlsb/index.ts`).
import type { Workbook } from '../model';
import type { XlsxLoadLimits } from '../read/limits';

/** Reads an .xlsb package. */
export async function loadXlsbWorkbook(
	bytes: Uint8Array,
	limits?: XlsxLoadLimits,
): Promise<Workbook> {
	const xlsb = await import('ooxml-core/xlsx/xlsb');
	return xlsb.loadXlsb(bytes, limits);
}
