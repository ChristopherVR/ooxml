/**
 * The character formats an element holds, for controls that say whether a selection agrees on one.
 *
 * @module render/character-formats
 */
import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';
import type { TableCellRef } from 'ooxml-core/pptx/editor/render/table-cells-text-style';

import { contentSegmentsInSelection } from './selection-format-state';
import { tableCellsTextFormat } from './table-cells-format';

/**
 * The format of each run of `element`, or of each of its cells (`cells`, else all), whose sizes are
 * points. None for an element without text.
 */
export function characterFormatsOf(
	element: PptxElement,
	cells?: readonly TableCellRef[],
): Partial<TextStyle>[] {
	if (element.type === 'table') {
		const all = element.tableData?.rows.flatMap((row, index) =>
			row.cells.flatMap((cell, col): TableCellRef[] =>
				cell.hMerge || cell.vMerge ? [] : [{ row: index, col }],
			),
		);
		return ((cells?.length ? cells : all) ?? []).map((cell) =>
			tableCellsTextFormat(element, [cell]),
		);
	}
	if (!hasTextProperties(element)) {
		return [];
	}
	const body = element.textStyle ?? {};
	const runs = contentSegmentsInSelection(element.textSegments, null);
	return runs.length ? runs.map((run) => ({ ...body, ...run.style })) : [body];
}
