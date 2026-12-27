import { createWorkbook, saveXlsx } from '../xlsx/index';
import { NEW_SHEET_RANGE } from './sheet-range';

export async function newWorkbook(): Promise<Uint8Array> {
	const workbook = createWorkbook();
	workbook.oleSize = NEW_SHEET_RANGE;
	return saveXlsx(workbook);
}
