// An Excel Binary Workbook (.xlsb) opened from the device is stored as the .xlsx the Excel editor
// saves; this module and the reader download only when such a file is imported.
import { loadWorkbook, saveWorkbook } from 'ooxml-core/xlsx/load';

/** `{ name, bytes }` of the .xlsx converted from the .xlsb `name` and `bytes`. */
export async function convertXlsb(name, bytes) {
	const workbook = await loadWorkbook(bytes, { fileName: name });
	return { name: name.replace(/\.xlsb$/i, '.xlsx'), bytes: await saveWorkbook(workbook, 'xlsx') };
}
