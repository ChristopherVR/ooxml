import type { HomeMixedInput } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';

import type { TableCellEditorState } from './ribbon-types';

/** The table a Home tab control reads, with the cells selected in it; undefined for no table. */
export function homeTableOf(
	element: PptxElement | null | undefined,
	table: TableCellEditorState | null | undefined,
): HomeMixedInput['table'] {
	if (element?.type !== 'table') {
		return undefined;
	}
	return {
		id: element.id,
		cells: table
			? (table.selectedCells ?? [{ row: table.rowIndex, col: table.columnIndex }])
			: undefined,
	};
}
