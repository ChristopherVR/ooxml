/**
 * The markup each save of a table starts from.
 *
 * A save writes the table's data into the frame the table was read from, and every undo step of
 * the table shares that frame. What the model cannot say (the crop of a cell's picture, the fill
 * the file gave the whole table, the runs of a cell) is only in that markup, so once a save has
 * written an edit over it an undo could not bring it back. The frame is therefore given a new copy
 * of the markup it came with before each save, and the data is written into the copy.
 *
 * @module table-save-source
 */
import type { XmlObject } from '../../types';
import { findCnvPrNode } from '../../utils/shape-ids';
import { xmlChild, xmlPath } from '../../utils/xml-access';
import { packageSaveCopy } from './package-save-copy';
import { frameExtentWidth } from './table-column-width-save';

/** The attributes of `p:cNvPr` that are written only when the model has a value for them. */
const NAMING_ATTRIBUTES = ['@_name', '@_descr', '@_title'] as const;

interface TableSaveSource {
	/** The table as it was before the first save wrote into it. */
	readonly table: XmlObject;
	/** The frame's width then, which the columns of `table` fill. */
	readonly frameWidth: number;
	/** What the frame said for each of {@link NAMING_ATTRIBUTES} then. */
	readonly naming: readonly (string | undefined)[];
	/** The copy the last save wrote into. Another table in the frame is a new start. */
	written: XmlObject;
}

const sources = new WeakMap<XmlObject, TableSaveSource>();

/**
 * Make `frame` ready for a save of its table. Returns the width its columns fill, which the save
 * scales them from when the frame has another width now.
 */
export function startTableSave(frame: XmlObject): number {
	const graphicData = xmlPath(frame, 'a:graphic', 'a:graphicData');
	const table = xmlChild(graphicData, 'a:tbl');
	if (!graphicData || !table) return frameExtentWidth(frame);
	const properties = findCnvPrNode(frame);
	const source = sources.get(frame);
	if (source?.written !== table) {
		const frameWidth = frameExtentWidth(frame);
		const naming = NAMING_ATTRIBUTES.map((key) => properties?.[key]);
		sources.set(frame, { table: packageSaveCopy(table), frameWidth, naming, written: table });
		return frameWidth;
	}
	source.written = packageSaveCopy(source.table);
	graphicData['a:tbl'] = source.written;
	for (const [index, key] of properties ? NAMING_ATTRIBUTES.entries() : []) {
		const value = source.naming[index];
		if (value === undefined) delete properties![key];
		else properties![key] = value;
	}
	return source.frameWidth;
}
