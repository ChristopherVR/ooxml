import { createEditSession, parseRange, saveXlsx } from 'ooxml-core/xlsx';
import { createTemplateWorkbook } from 'ooxml-core/xlsx/ui';

const fill = (rgb) => ({ type: 'pattern', pattern: 'solid', fgColor: { rgb } });

/** Give the editor's built-in sheets room to print. Keep its inputs, number formats and formulas. */
export function makeWorkbook({ id }, customise) {
	const sheet = createEditSession(createTemplateWorkbook(id, (label) => label));
	const budget = id === 'budget';
	const style = (refs, patch) => sheet.applyStyle(0, refs.map(parseRange), patch);
	const align = (refs, horizontal) =>
		style(refs, { alignment: { vertical: 'center', horizontal, indent: 1 } });

	sheet.setPrintOptions(0, { horizontalCentered: true });
	sheet.setColumnWidth(0, [0], 28);
	sheet.setColumnWidth(0, [1, 2, 3], 18);
	sheet.merge(0, parseRange('A1:D1'), 'merge');
	sheet.setRowHeight(0, [0], 42);
	style(['A1:D1'], {
		fill: fill('E2F1E9'),
		font: { size: 21, color: { rgb: '104431' } },
		alignment: { horizontal: 'left', vertical: 'center', indent: 1 },
	});

	const header = budget ? 3 : 7;
	const total = budget ? 10 : 15;
	sheet.setRowHeight(0, [header - 1, total - 1], 28);
	sheet.setRowHeight(0, budget ? [3, 4, 5, 6, 7, 8] : [2, 3, 4, 7, 8, 9, 11, 12, 13], 24);
	align([`A${header}:A10`], 'left');
	align([`B${header}:D10`], 'right');
	style(budget ? ['A4:D4', 'A6:D6', 'A8:D8'] : ['A8:D8', 'A10:D10'], { fill: fill('F1F7F4') });
	if (!budget) {
		align(['A3:B5', 'C12:C15'], 'left');
		align(['D12:D15'], 'right');
		style(['A3:A5'], { font: { bold: true, color: { rgb: '285A47' } } });
	}
	style([budget ? 'A10:D10' : 'C15:D15'], {
		fill: fill('D3ECDD'),
		font: { bold: true, color: { rgb: '104431' } },
	});
	customise?.(sheet, style);
	return saveXlsx(sheet.workbook);
}
