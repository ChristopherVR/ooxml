// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
/**
 * Writes the tracked property changes of tables and sections (`w:tblPrChange`, `w:tblGridChange`,
 * `w:trPrChange`, `w:tcPrChange`, `w:sectPrChange`) where the model's revisions differ from the
 * source: an accepted or rejected change is removed, a change recorded in the editor is written
 * with a snapshot built from the source XML and the prior fields it recorded.
 */
import type { Revision, Table, TableCell } from './model';
import type { TableRowProperties } from './table-model';
import { flatCells, flatRows } from './parse-content-control';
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
import { writeRevisionMetadata } from './write-revisions';
import { first, importElement, makeW, parseXml, type XmlDocument, type XmlElement } from './xml';
import { WORD_NS } from './xml';
import { propertiesSignature } from './revision-properties';

const same = (a: unknown, b: unknown) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);

function removeNamed(parent: XmlElement, local: string): void {
	for (const child of Array.from(parent.childNodes))
		if (
			child.nodeType === 1 &&
			(child as XmlElement).namespaceURI === WORD_NS &&
			(child as XmlElement).localName === local
		)
			parent.removeChild(child);
}

function propertiesOf(doc: XmlDocument, owner: XmlElement, local: string): XmlElement {
	const existing = first(owner, local);
	if (existing) return existing;
	const created = makeW(doc, local);
	owner.insertBefore(created, owner.firstChild);
	return created;
}

/** The detached snapshot a change holds: the imported XML, or `build` for a recorded change. */
function snapshot(
	doc: XmlDocument,
	revision: Revision,
	local: string,
	build: () => XmlElement | undefined,
): XmlElement {
	const xml = revision.previousPropertiesXml;
	const parsed = xml ? parseXml(xml).documentElement : undefined;
	const element = parsed ? importElement(doc, parsed) : (build() ?? makeW(doc, local));
	removeNamed(element, `${local}Change`);
	return element;
}

/** Replaces the `<local>Change` of `props` when the revision differs from the source's. */
export function syncChange(
	doc: XmlDocument,
	props: XmlElement,
	local: string,
	next: Revision | undefined,
	base: Revision | undefined,
	build: () => XmlElement | undefined,
	metadata = true,
): void {
	if (same(next, base)) return;
	removeNamed(props, `${local}Change`);
	if (!next) return;
	const change = makeW(doc, `${local}Change`);
	if (metadata) writeRevisionMetadata(change, next);
	else change.setAttributeNS(WORD_NS, 'w:id', next.id);
	change.appendChild(snapshot(doc, next, local, build));
	// Each change element is the last child of its properties.
	props.appendChild(change);
}

const cellKey = (cell: TableCell) => cell.paragraphs[0]?.id;

/**
 * Puts a rejected `w:tblPrEx` snapshot in place of `current`. Exceptions that only repeat the
 * table's own properties are dropped, as Word drops them, and so is an exception left empty.
 */
function replaceExceptions(
	doc: XmlDocument,
	owner: XmlElement,
	current: XmlElement,
	xml: string | undefined,
	tblPr: XmlElement | undefined,
): void {
	const parsed = xml ? parseXml(xml).documentElement : undefined;
	const element = parsed ? importElement(doc, parsed) : current;
	const own = new Set(
		Array.from(tblPr?.childNodes ?? [])
			.filter((child) => child.nodeType === 1)
			.map((child) => propertiesSignature(child as XmlElement)),
	);
	for (const child of Array.from(element.childNodes))
		if (child.nodeType !== 1 || own.has(propertiesSignature(child as XmlElement)))
			element.removeChild(child);
	if (!element.childNodes.length) owner.removeChild(current);
	else if (element !== current) owner.replaceChild(element, current);
}

/** Removes a properties element the resolution left empty. */
function dropEmpty(owner: XmlElement, local: string): void {
	const props = first(owner, local);
	if (props && !props.childNodes.length && !props.attributes.length) owner.removeChild(props);
}

/** A clone of a source element's properties, patched to the recorded prior fields. */
function priorTableProperties(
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
	return first(temp, 'tblPr');
}

function priorRow(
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
	if (built) for (const name of ['ins', 'del']) removeNamed(built, name);
	return built;
}

function priorCell(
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
	return first(temp, 'tcPr');
}

/** The prior fields a recorded change holds; `null` (unset) becomes a missing key. */
export const recorded = <T>(revision: Revision | undefined) =>
	Object.fromEntries(
		Object.entries(revision?.previousProperties ?? {}).filter(([, value]) => value !== null),
	) as Partial<T>;

/**
 * Brings the property changes of a written table in line with the model. `source` is a clone of
 * the table's XML as it was read (before the writer patched it), `base` its parsed model.
 */
export function writeTablePropertyRevisions(
	doc: XmlDocument,
	table: Table,
	node: XmlElement,
	base: Table | undefined,
	source: XmlElement | undefined,
): void {
	if (!same(table.formatRevision, base?.formatRevision))
		syncChange(
			doc,
			propertiesOf(doc, node, 'tblPr'),
			'tblPr',
			table.formatRevision,
			base?.formatRevision,
			() => priorTableProperties(doc, source, base, recorded<Table>(table.formatRevision)),
		);
	const grid = first(node, 'tblGrid');
	if (grid)
		syncChange(
			doc,
			grid,
			'tblGrid',
			table.gridRevision,
			base?.gridRevision,
			() => {
				const element = makeW(doc, 'tblGrid');
				for (const width of recorded<Table>(table.gridRevision).grid ?? []) {
					const column = makeW(doc, 'gridCol');
					column.setAttributeNS(WORD_NS, 'w:w', String(width));
					element.appendChild(column);
				}
				return element;
			},
			false,
		);
	const baseRows = new Map<string, { index: number; cells: Map<string, number> }>();
	base?.rows.forEach((row, index) => {
		const cells = new Map<string, number>();
		row.forEach((cell, cellIndex) => {
			const key = cellKey(cell);
			if (key) cells.set(key, cellIndex);
		});
		const key = row[0] && cellKey(row[0]);
		if (key) baseRows.set(key, { index, cells });
	});
	const sourceRows = source ? flatRows(source).map((row) => row.element) : [];
	flatRows(node).forEach(({ element: tr }, rowIndex) => {
		const row = table.rows[rowIndex];
		if (!row) return;
		const match = row[0] && cellKey(row[0]) ? baseRows.get(cellKey(row[0])!) : undefined;
		const baseRow = match ? base?.rowProperties?.[match.index] : undefined;
		const next = table.rowProperties?.[rowIndex];
		if (!same(next?.formatRevision, baseRow?.formatRevision))
			syncChange(
				doc,
				propertiesOf(doc, tr, 'trPr'),
				'trPr',
				next?.formatRevision,
				baseRow?.formatRevision,
				() =>
					priorRow(doc, match && sourceRows[match.index], baseRow, recorded(next?.formatRevision)),
			);
		const exceptions = first(tr, 'tblPrEx');
		if (exceptions && !same(next?.exceptionsRevision, baseRow?.exceptionsRevision)) {
			const snapshot = baseRow?.exceptionsRevision?.previousPropertiesXml;
			removeNamed(exceptions, 'tblPrExChange');
			// A rejection puts the snapshot back; either way Word drops exceptions that repeat the
			// table's own properties once the change is resolved.
			if (!next?.exceptionsRevision)
				replaceExceptions(
					doc,
					tr,
					exceptions,
					snapshot && !same(next?.tableOverrides, baseRow?.tableOverrides) ? snapshot : undefined,
					first(node, 'tblPr'),
				);
		}
		dropEmpty(tr, 'trPr');
		const sourceCells = match && sourceRows[match.index] ? flatCells(sourceRows[match.index]!) : [];
		flatCells(tr).forEach(({ element: tc }, cellIndex) => {
			const cell = row[cellIndex];
			if (!cell) return;
			const key = cellKey(cell);
			const baseIndex = key ? match?.cells.get(key) : undefined;
			const baseCell =
				baseIndex === undefined || !match ? undefined : base?.rows[match.index]?.[baseIndex];
			if (same(cell.formatRevision, baseCell?.formatRevision)) return;
			syncChange(
				doc,
				propertiesOf(doc, tc, 'tcPr'),
				'tcPr',
				cell.formatRevision,
				baseCell?.formatRevision,
				() =>
					priorCell(
						doc,
						baseIndex === undefined ? undefined : sourceCells[baseIndex]?.element,
						baseCell,
						recorded(cell.formatRevision),
					),
			);
		});
	});
}

/** Whether a table's property changes differ from its source's (so the writer must sync them). */
export function tablePropertyRevisionsChanged(table: Table, base: Table | undefined): boolean {
	const all = (item: Table | undefined) =>
		item && [
			item.formatRevision,
			item.gridRevision,
			item.rowProperties?.map((row) => row.formatRevision),
			item.rows.map((row) => row.map((cell) => cell.formatRevision)),
		];
	return !same(all(table), all(base));
}

/** Writes a table through `write`, then its property changes where they differ from the source. */
export function writeTrackedTable(
	doc: XmlDocument,
	table: Table,
	node: XmlElement,
	base: Table | undefined,
	write: () => XmlElement,
): XmlElement {
	const changed = tablePropertyRevisionsChanged(table, base);
	const source = changed ? (node.cloneNode(true) as XmlElement) : undefined;
	const written = write();
	if (changed) writeTablePropertyRevisions(doc, table, written, base, source);
	return written;
}
