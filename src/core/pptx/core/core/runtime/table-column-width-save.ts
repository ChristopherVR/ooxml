import type { XmlObject } from '../../types';
import { xmlChild, xmlChildren } from '../../utils/xml-access';
import { at } from '../../../../geometry/indexed';

/** Update an existing grid in place, retaining its total extent and column metadata. */
export function writeTableColumnWidths(tbl: XmlObject, columnWidths: readonly number[]): void {
	const columns = xmlChildren(xmlChild(tbl, 'a:tblGrid'), 'a:gridCol');
	if (!columns.length || columns.length !== columnWidths.length) {
		return;
	}
	const existingWidths = columns.map((column) => {
		const value = column['@_w'];
		return typeof value === 'number' || (typeof value === 'string' && value.trim() !== '')
			? Number(value)
			: NaN;
	});
	if (existingWidths.some((width) => !Number.isSafeInteger(width) || width < 0)) {
		return;
	}
	const totalWidth = existingWidths.reduce((sum, width) => sum + width, 0);
	if (!Number.isSafeInteger(totalWidth) || totalWidth <= 0) {
		return;
	}
	if (columnWidths.some((width) => !Number.isFinite(width) || width < 0)) {
		return;
	}
	// The model contains proportions, not arbitrary weights. Do not invent a
	// normalization policy for invalid input; permit floating-point sum error.
	const sum = columnWidths.reduce((total, width) => total + width, 0);
	if (Math.abs(sum - 1) > Number.EPSILON * columnWidths.length * 4) {
		return;
	}

	// Round boundaries rather than each width independently so repeated saves
	// do not grow or shrink the grid by rounding individual column extents.
	let cumulative = 0;
	let previousBoundary = 0;
	for (let index = 0; index < columns.length; index++) {
		// `columnWidths` has one entry per column (checked above).
		cumulative += at(columnWidths, index);
		const boundary =
			index === columns.length - 1
				? totalWidth
				: Math.min(totalWidth, Math.round(cumulative * totalWidth));
		const width = boundary - previousBoundary;
		if (width !== existingWidths[index]) {
			at(columns, index)['@_w'] = String(width);
		}
		previousBoundary = boundary;
	}
}

/** The width of a graphic frame's `p:xfrm/a:ext`, in EMU. */
export function frameExtentWidth(frame: XmlObject): number {
	return Number(xmlChild(xmlChild(frame, 'p:xfrm'), 'a:ext')?.['@_cx']);
}

/**
 * PowerPoint sizes a table by its `a:gridCol` widths, not by the frame's `a:ext`, so a frame that
 * was made wider or narrower takes its columns along. `before` is the width the frame was saved
 * with; an unresized frame keeps its grid even where the two never agreed.
 */
export function scaleTableGridToFrame(frame: XmlObject, before: number): void {
	const after = frameExtentWidth(frame);
	if (!(before > 0) || !(after > 0) || Math.abs(after - before) <= 1) {
		return;
	}
	const tbl = xmlChild(xmlChild(xmlChild(frame, 'a:graphic'), 'a:graphicData'), 'a:tbl');
	const columns = xmlChildren(xmlChild(tbl, 'a:tblGrid'), 'a:gridCol');
	const widths = columns.map((column) => Number(column['@_w']));
	if (widths.some((width) => !Number.isFinite(width) || width < 0)) {
		return;
	}
	for (const [index, column] of columns.entries()) {
		column['@_w'] = String(Math.round((widths[index]! * after) / before));
	}
}
