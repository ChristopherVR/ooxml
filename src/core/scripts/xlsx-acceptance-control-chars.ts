// An Excel acceptance case for text XML 1.0 cannot carry: Excel's own control-character workbook
// (`excel-control-chars.xlsx`) with control characters, CR, U+FFFE/U+FFFF, lone surrogates and
// literal `_x0041_` sequences written into every kind of user text the writer saves. Excel must
// open the result without repair (`xlsx-excel-acceptance.ps1`).
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { putCell } from '../xlsx/cells';
import type { Workbook } from '../xlsx/model';
import { loadXlsx } from '../xlsx/read/index';

const NASTY = `x\u0000\u0002\r\ufffe\uffff\ud800y\udc00z _x0041_`;

export async function controlCharsBuild(fixtures: string): Promise<Workbook> {
	const wb = await loadXlsx(readFileSync(join(fixtures, 'excel-control-chars.xlsx')));
	const sheet = wb.sheets[0]!;
	putCell(sheet, 7, 0, { value: NASTY, styleId: 0 });
	putCell(sheet, 8, 0, { value: null, formula: '"_x0041_"&"_x005F_"', styleId: 0 });
	wb.sheets[1]!.name = 'sh\u0002eet _x0041_';
	wb.definedNames[0]!.comment = NASTY;
	for (const link of sheet.hyperlinks) link.tooltip = NASTY;
	for (const validation of sheet.dataValidations) {
		validation.prompt = NASTY;
		validation.error = NASTY;
	}
	for (const comment of sheet.comments) comment.text = NASTY;
	wb.properties = { ...wb.properties, title: NASTY, subject: NASTY };
	return wb;
}
