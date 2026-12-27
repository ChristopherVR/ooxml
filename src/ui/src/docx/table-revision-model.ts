// A table's "Formatted Table" change between the editor's table node and the document model.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import {
	CELL_PROPERTY_KEYS,
	ROW_PROPERTY_KEYS,
	TABLE_PROPERTY_KEYS,
	tablePropertyRevisions,
	type Revision,
	type Table,
	type TableCell,
} from 'ooxml-core/docx';
import { withPriorAttributes, type TablePropertyRevision } from 'ooxml-core/docx/ui';

/** The model table from before a recorded change's first edit, by the change's prior attributes. */
const priorTables = new WeakMap<object, Table>();

const cellKey = (cell: TableCell) => cell.paragraphs[0]?.id ?? '';

/** The `propertyRevision` node attribute of a model table: its revisions read from a file. */
export function tableRevisionAttribute(table: Table): TablePropertyRevision | null {
	const revisions = tablePropertyRevisions(table);
	const named = revisions.find((revision) => revision.author) ?? revisions[0];
	if (!named) return null;
	const cells: Record<string, Revision> = {};
	for (const row of table.rows)
		for (const cell of row) if (cell.formatRevision) cells[cellKey(cell)] = cell.formatRevision;
	return {
		id: named.id,
		author: named.author,
		date: named.date ?? '',
		source: {
			...(table.formatRevision && { table: table.formatRevision }),
			...(table.gridRevision && { grid: table.gridRevision }),
			cells,
		},
	};
}

/** The fields of `keys` in `source`, an unset one as `null` (which a rejection clears). */
function fields(source: object, keys: readonly string[]): Record<string, unknown> {
	const record = source as Record<string, unknown>;
	return Object.fromEntries(keys.map((key) => [key, structuredClone(record[key] ?? null)]));
}

/**
 * Brings the revisions of `table`, converted from `node`, in line with the node's change: none,
 * those read from a file, or a change recorded in the editor, whose prior properties come from
 * converting the node with its prior attributes (`convert`). Word writes a recorded change on the
 * table, its grid, and every row and cell, each with its complete prior properties.
 */
export function withTableRevision(
	node: ProseMirrorNode,
	table: Table,
	convert: (node: ProseMirrorNode) => Table,
	before?: Table,
): Table {
	const change = node.attrs.propertyRevision as TablePropertyRevision | null;
	delete table.formatRevision;
	delete table.gridRevision;
	for (const row of table.rows) for (const cell of row) delete cell.formatRevision;
	if (!change) return table;
	if (change.source) {
		const { table: own, grid, cells = {} } = change.source;
		if (own) table.formatRevision = own;
		if (grid) table.gridRevision = grid;
		for (const row of table.rows)
			for (const cell of row) {
				const revision = cells[cellKey(cell)];
				if (revision) cell.formatRevision = revision;
			}
		return table;
	}
	if (!change.prior) return table;
	// The model from before the first change is the prior table: the editor rebuilds some fields
	// (shading, alignment) from the model rather than the node. A table met first with a change
	// (after a reload) converts its prior attributes instead.
	let prior = priorTables.get(change.prior);
	if (!prior) {
		prior = before ? structuredClone(before) : convert(withPriorAttributes(node, change.prior));
		priorTables.set(change.prior, prior);
	}
	const revision = (kind: Revision['kind'], suffix: string, previous: Record<string, unknown>) => ({
		id: `${change.id}${suffix}`,
		kind,
		author: change.author,
		date: change.date,
		previousProperties: previous,
	});
	table.formatRevision = revision('tableChange', '', fields(prior, TABLE_PROPERTY_KEYS));
	if (table.grid || prior.grid)
		table.gridRevision = revision('tableChange', '-grid', { grid: prior.grid ?? null });
	const rows = (table.rowProperties ??= []);
	// Rows and columns come and go while the change waits: a new one has no earlier properties.
	const places = new Map(
		prior.rows.flatMap((row, r) => row.map((cell) => [cellKey(cell), { row: r, cell }] as const)),
	);
	table.rows.forEach((row, rowIndex) => {
		const properties = (rows[rowIndex] ??= {});
		const place = row.map((cell) => places.get(cellKey(cell))).find(Boolean);
		if (!place) return;
		const before = prior.rowProperties?.[place.row] ?? {};
		properties.formatRevision = revision(
			'rowChange',
			`-r${rowIndex}`,
			fields(before, ROW_PROPERTY_KEYS),
		);
		row.forEach((cell, cellIndex) => {
			const priorCell = places.get(cellKey(cell))?.cell;
			if (priorCell)
				cell.formatRevision = revision(
					'cellChange',
					`-r${rowIndex}c${cellIndex}`,
					fields(priorCell, CELL_PROPERTY_KEYS),
				);
		});
	});
	return table;
}
