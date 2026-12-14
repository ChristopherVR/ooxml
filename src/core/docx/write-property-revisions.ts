// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
/**
 * Writes the tracked property changes of tables and sections (`w:tblPrChange`, `w:tblGridChange`,
 * `w:trPrChange`, `w:tcPrChange`, `w:sectPrChange`) where the model's revisions differ from the
 * source: an accepted or rejected change is removed, a new one written with its snapshot (built
 * from the source XML and the prior fields it recorded for a change made in the editor).
 */
import { writeResolvedCells } from './write-cell-revisions';
import { CELL_MARK_NAMES } from './table-cell-revisions';
import type { Revision, Table, TableCell } from './model';
import { flatCells, flatRows } from './parse-content-control';
import {
	priorCellSnapshot,
	priorGridSnapshot,
	priorRowSnapshot,
	priorTableSnapshot,
} from './write-table-change-snapshots';
import { writeRevisionMetadata } from './write-revisions';
import {
	children,
	first,
	importElement,
	makeW,
	parseXml,
	type XmlDocument,
	type XmlElement,
} from './xml';
import { WORD_NS } from './xml';
import { propertiesSignature } from './revision-properties';

const same = (a: unknown, b: unknown) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);

function removeNamed(parent: XmlElement, local: string): void {
	for (const child of children(parent, local)) parent.removeChild(child);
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
	syncChange(
		doc,
		propertiesOf(doc, node, 'tblPr'),
		'tblPr',
		table.formatRevision,
		base?.formatRevision,
		() => priorTableSnapshot(doc, source, base, table.formatRevision),
	);
	const grid = first(node, 'tblGrid');
	if (grid)
		syncChange(
			doc,
			grid,
			'tblGrid',
			table.gridRevision,
			base?.gridRevision,
			() => priorGridSnapshot(doc, source, table.gridRevision),
			false,
		);
	// Any surviving cell can identify its row, including after removing the first column.
	const baseRows = new Map<string, number>();
	base?.rows.forEach((row, index) => {
		for (const cell of row) {
			const key = cellKey(cell);
			if (key) baseRows.set(key, index);
		}
	});
	const sourceRows = source ? flatRows(source).map((row) => row.element) : [];
	flatRows(node).forEach(({ element: tr }, rowIndex) => {
		const row = table.rows[rowIndex];
		if (!row) return;
		const rowKey = row.map(cellKey).find((id) => id && baseRows.has(id));
		const match = rowKey ? baseRows.get(rowKey) : undefined;
		const baseRow = match === undefined ? undefined : base?.rowProperties?.[match];
		const next = table.rowProperties?.[rowIndex];
		syncChange(
			doc,
			propertiesOf(doc, tr, 'trPr'),
			'trPr',
			next?.formatRevision,
			baseRow?.formatRevision,
			() =>
				priorRowSnapshot(
					doc,
					match === undefined ? undefined : sourceRows[match],
					baseRow,
					next?.formatRevision,
				),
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
		const sourceRow = match === undefined ? undefined : sourceRows[match];
		const baseCells = match === undefined ? [] : (base?.rows[match] ?? []);
		const sourceCells = sourceRow ? flatCells(sourceRow) : [];
		flatCells(tr).forEach(({ element: tc }, cellIndex) => {
			const cell = row[cellIndex];
			if (!cell) return;
			const key = cellKey(cell);
			const baseIndex = key ? baseCells.findIndex((item) => cellKey(item) === key) : -1;
			const baseCell = baseCells[baseIndex];
			const mark = cell.cellRevision;
			if (
				(mark?.kind === 'cellInsert' || mark?.kind === 'cellDelete') &&
				!same(mark, baseCell?.cellRevision)
			) {
				const props = propertiesOf(doc, tc, 'tcPr');
				for (const name of CELL_MARK_NAMES) removeNamed(props, name);
				const element = makeW(doc, mark.kind === 'cellInsert' ? 'cellIns' : 'cellDel');
				writeRevisionMetadata(element, mark);
				props.insertBefore(element, first(props, 'tcPrChange') ?? null);
			}
			if (same(cell.formatRevision, baseCell?.formatRevision)) return;
			syncChange(
				doc,
				propertiesOf(doc, tc, 'tcPr'),
				'tcPr',
				cell.formatRevision,
				baseCell?.formatRevision,
				() =>
					priorCellSnapshot(doc, sourceCells[baseIndex]?.element, baseCell, cell.formatRevision),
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
			item.rowProperties?.map((row) => [row.formatRevision, row.exceptionsRevision]),
			item.rows.map((row) => row.map((cell) => [cell.formatRevision, cell.cellRevision])),
		];
	return !same(all(table), all(base));
}

/** Writes a table through `write`, then its property changes where they differ from the source. */
export function writeTrackedTable(
	doc: XmlDocument,
	table: Table,
	node: XmlElement,
	base: Table | undefined,
	write: (table: Table) => XmlElement,
): XmlElement {
	const changed = tablePropertyRevisionsChanged(table, base);
	const source = changed ? (node.cloneNode(true) as XmlElement) : undefined;
	const written = writeResolvedCells(doc, table, base, write);
	if (changed) writeTablePropertyRevisions(doc, table, written, base, source);
	return written;
}
