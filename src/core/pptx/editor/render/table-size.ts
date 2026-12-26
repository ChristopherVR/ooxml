/**
 * Table Layout > Table Size. A table is as high as its rows and as wide as its columns, so a new
 * height scales every row by the same ratio; the columns are kept as shares of the width.
 */
import { MIN_ELEMENT_SIZE } from '../../core/constants';
import type { TablePptxElement } from '../../core/types';
import { canInteractWithElement } from './element-locks';

/** The largest table side the command takes, in px (as for shapes). */
const MAX_TABLE_SIZE = 9600;

/** Whether the table keeps its aspect ratio when one side is set. */
export const tableAspectLocked = (element: TablePptxElement): boolean =>
	!canInteractWithElement(element, 'changeAspect');

export function tableSizeLimits(
	element: TablePptxElement,
	axis: 'height' | 'width',
): { min: number; max: number } | undefined {
	if (!element.tableData?.rows.length || !canInteractWithElement(element, 'resize')) {
		return undefined;
	}
	const other = axis === 'height' ? 'width' : 'height';
	const size = element[axis];
	if (!(size > 0) || !(element[other] > 0)) return undefined;
	if (!tableAspectLocked(element)) return { min: MIN_ELEMENT_SIZE, max: MAX_TABLE_SIZE };
	const scale = element[other] / size;
	const min = Math.max(MIN_ELEMENT_SIZE, MIN_ELEMENT_SIZE / scale);
	const max = Math.min(MAX_TABLE_SIZE, MAX_TABLE_SIZE / scale);
	return min <= max ? { min, max } : undefined;
}

/** The rows of the table when it is `height` px high; the ones it has when that is its height. */
export function tableRowsAtHeight(
	{ tableData, height: before }: Pick<TablePptxElement, 'tableData' | 'height'>,
	height: number,
): NonNullable<TablePptxElement['tableData']>['rows'] | undefined {
	const rows = tableData?.rows;
	if (!rows?.length || !(before > 0) || height === before) return rows;
	const even = before / rows.length;
	return rows.map((row) => ({
		...row,
		height: ((row.height && row.height > 0 ? row.height : even) * height) / before,
	}));
}

/** The patch that gives the table one new side, or `undefined` when it cannot take it. */
export function resizeTablePatch(
	element: TablePptxElement,
	axis: 'height' | 'width',
	value: number,
): Pick<TablePptxElement, 'width' | 'height' | 'tableData'> | undefined {
	const limits = tableSizeLimits(element, axis);
	const data = element.tableData;
	if (!limits || !data || !(value >= limits.min && value <= limits.max)) return undefined;
	if (value === element[axis]) return undefined;
	const ratio = value / element[axis];
	const locked = tableAspectLocked(element);
	const width = axis === 'width' || locked ? element.width * ratio : element.width;
	const height = axis === 'height' || locked ? element.height * ratio : element.height;
	const rows = tableRowsAtHeight(element, height) ?? data.rows;
	return { width, height, tableData: rows === data.rows ? data : { ...data, rows } };
}
