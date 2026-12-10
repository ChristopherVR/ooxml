// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
/**
 * The snapshot a table change recorded in the editor writes (`w:tblPrChange`, `w:tblGridChange`,
 * `w:trPrChange`, `w:tcPrChange`): the source properties patched to the prior fields the revision
 * recorded. A change without recorded fields keeps the source properties as its prior ones.
 */
import {
	patchCellFlags,
	patchTableFloating,
	patchTableWritten,
} from './write-table-extra-properties';
import type { Revision, Table, TableCell } from './model';
import type { TableRowProperties } from './table-model';
import { patchTableProperties, patchCellWidth } from './write-table-level-properties';
import {
	patchCellBorders,
	patchCellMargins,
	patchCellShading,
	patchCellTextDirection,
	patchCellVerticalAlignment,
	patchRowProperties,
	patchTableMargins,
} from './write-table-properties';
import { children, first, makeW, WORD_NS, type XmlDocument, type XmlElement } from './xml';

/** The prior fields a recorded change holds; `null` (unset) becomes a missing key. */
const recorded = <T>(revision: Revision | undefined) =>
	revision?.previousProperties &&
	(Object.fromEntries(
		Object.entries(revision.previousProperties).filter(([, value]) => value !== null),
	) as Partial<T>);

const sourceProperties = (source: XmlElement | undefined, local: string) =>
	source && (first(source, local)?.cloneNode(true) as XmlElement | undefined);

/** A clone of a source element's properties, patched to the recorded prior fields. */
function tableSnapshot(
	doc: XmlDocument,
	source: XmlElement | undefined,
	base: Table | undefined,
	prior: Partial<Table>,
) {
	const temp = makeW(doc, 'tbl');
	const tblPr = source && first(source, 'tblPr');
	if (tblPr) temp.appendChild(tblPr.cloneNode(true));
	const fields = { ...(base ?? { type: 'table', id: '', rows: [] }), ...prior } as Table;
	patchTableProperties(doc, fields, temp, base);
	patchTableMargins(doc, fields, temp, base);
	patchTableFloating(doc, temp, fields.floating, base?.floating);
	patchTableWritten(doc, temp, fields, base);
	return first(temp, 'tblPr');
}

function rowSnapshot(
	doc: XmlDocument,
	source: XmlElement | undefined,
	base: TableRowProperties | undefined,
	prior: Partial<TableRowProperties>,
) {
	const temp = makeW(doc, 'tr');
	const trPr = source && first(source, 'trPr');
	if (trPr) temp.appendChild(trPr.cloneNode(true));
	patchRowProperties(doc, temp, { ...base, ...prior }, base);
	const built = first(temp, 'trPr');
	if (built)
		for (const name of ['ins', 'del'])
			for (const child of children(built, name)) built.removeChild(child);
	return built;
}

function cellSnapshot(
	doc: XmlDocument,
	source: XmlElement | undefined,
	base: TableCell | undefined,
	prior: Partial<TableCell>,
) {
	const temp = makeW(doc, 'tc');
	const tcPr = source && first(source, 'tcPr');
	if (tcPr) temp.appendChild(tcPr.cloneNode(true));
	const before = base ?? { paragraphs: [] };
	const fields = { ...before, ...prior } as TableCell;
	patchCellWidth(doc, temp, fields, before);
	patchCellBorders(doc, temp, fields.borders, before.borders);
	patchCellShading(doc, temp, fields, before);
	patchCellMargins(doc, temp, fields.margins, before.margins);
	patchCellVerticalAlignment(doc, temp, fields.verticalAlign, before.verticalAlign);
	patchCellTextDirection(doc, temp, fields.textDirection, before.textDirection);
	patchCellFlags(doc, temp, fields, before);
	return first(temp, 'tcPr');
}

/** The `w:tblPr` snapshot of a table change. */
export function priorTableSnapshot(
	doc: XmlDocument,
	source: XmlElement | undefined,
	base: Table | undefined,
	revision: Revision | undefined,
) {
	const prior = recorded<Table>(revision);
	return prior ? tableSnapshot(doc, source, base, prior) : sourceProperties(source, 'tblPr');
}

/** The `w:tblGrid` snapshot of a grid change. */
export function priorGridSnapshot(
	doc: XmlDocument,
	source: XmlElement | undefined,
	revision: Revision | undefined,
) {
	const grid = recorded<Table>(revision)?.grid;
	if (!grid) return sourceProperties(source, 'tblGrid');
	const element = makeW(doc, 'tblGrid');
	for (const width of grid) {
		const column = makeW(doc, 'gridCol');
		column.setAttributeNS(WORD_NS, 'w:w', String(width));
		element.appendChild(column);
	}
	return element;
}

/** The `w:trPr` snapshot of a row change (`source` is the source row). */
export function priorRowSnapshot(
	doc: XmlDocument,
	source: XmlElement | undefined,
	base: TableRowProperties | undefined,
	revision: Revision | undefined,
) {
	const prior = recorded<TableRowProperties>(revision);
	return prior ? rowSnapshot(doc, source, base, prior) : sourceProperties(source, 'trPr');
}

/** The `w:tcPr` snapshot of a cell change (`source` is the source cell). */
export function priorCellSnapshot(
	doc: XmlDocument,
	source: XmlElement | undefined,
	base: TableCell | undefined,
	revision: Revision | undefined,
) {
	const prior = recorded<TableCell>(revision);
	return prior ? cellSnapshot(doc, source, base, prior) : sourceProperties(source, 'tcPr');
}
