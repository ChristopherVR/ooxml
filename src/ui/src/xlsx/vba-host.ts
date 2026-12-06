import { effectiveStyleId, styleAt } from 'ooxml-core/xlsx';
import { excelVbaHost, VbaHostError } from 'ooxml-core/vba/run';
import type { EditorCore } from './editor-core';
import { canEditNow, commitPending } from './host-workflows';

export function workbookVbaHost(core: EditorCore) {
	return excelVbaHost({
		name: () => core.fileName,
		activeSheet: () => core.activeSheet,
		readOnly: () => !canEditNow(core) || !!core.collab.wanted,
		sheets: () =>
			(core.workbook?.sheets ?? []).map((sheet) => ({
				get name() {
					return sheet.name;
				},
				read: (row, col) => sheet.rows.get(row)?.get(col)?.value ?? null,
				write: (range, values) => {
					const workbook = core.workbook;
					const session = core.session;
					const index = workbook?.sheets.indexOf(sheet) ?? -1;
					if (!workbook || !session || index < 0 || !canEditNow(core) || core.collab.wanted)
						throw new VbaHostError(1004);
					if (sheet.protection?.sheet) {
						for (let row = range.start.row; row <= range.end.row; row++) {
							for (let col = range.start.col; col <= range.end.col; col++) {
								const style = styleAt(workbook, effectiveStyleId(sheet, row, col));
								if (style.protection?.locked !== false) throw new VbaHostError(1004);
							}
						}
					}
					if (!commitPending(core)) throw new VbaHostError(1004);
					session.setRangeValues(index, range.start, values);
				},
			})),
	});
}
