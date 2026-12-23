/** The text formatting of a table cell, read and changed as one. */
import type { TextStyle } from '../../../index';
import {
	applyTableCellsTextStyle,
	type TableCellTextStyleUpdate,
} from '../../../editor/render/table-cells-text-style';
import { pixelsToPoints, pointsToPixels } from '../../tools/point-units';
import { unsupported } from '../errors';
import type { CellModel } from './tables';

/** The run formatting of a cell in `TextStyle` units; cells keep their sizes in points. */
export function cellStyles({ cell }: CellModel): TextStyle[] {
	const base = {
		bold: cell.style?.bold,
		italic: cell.style?.italic,
		underline: cell.style?.underline,
		color: cell.style?.color,
		fontFamily: cell.style?.fontFamily,
		fontSize: cell.style?.fontSize,
	};
	const runs = (cell.textRuns ?? []).filter((run) => !run.isParagraphBreak && !run.isLineBreak);
	return (runs.length > 0 ? runs : [{}]).map((run) => {
		const own = Object.fromEntries(Object.entries(run).filter(([, value]) => value !== undefined));
		const { fontSize, ...style } = { ...base, ...own } as TextStyle;
		return {
			...style,
			...(fontSize !== undefined && { fontSize: pointsToPixels(fontSize) }),
		};
	});
}

export function restyleCell(
	{ element, row, column }: CellModel,
	update: TableCellTextStyleUpdate,
): void {
	Object.assign(element, applyTableCellsTextStyle(element, [{ row, col: column }], update));
}

export function applyFont(model: CellModel, updates: Partial<TextStyle>): void {
	const { fontSize, underlineStyle, bold, italic, underline, strikethrough, color, fontFamily } =
		updates;
	if (underlineStyle !== undefined && underlineStyle !== 'sng')
		throw unsupported('Table text has a single underline or none in this object model');
	const update: TableCellTextStyleUpdate = {
		...(bold !== undefined && { bold }),
		...(italic !== undefined && { italic }),
		...(underline !== undefined && { underline }),
		...(strikethrough !== undefined && { strikethrough }),
		...(color !== undefined && { color }),
		...(fontFamily !== undefined && { fontFamily }),
		...(fontSize !== undefined && { fontSize: pixelsToPoints(fontSize) }),
	};
	restyleCell(model, update);
}
