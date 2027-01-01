import type { Node } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { AttrStep, type Step } from 'prosemirror-transform';
import type { Revision } from '../model';
import { jsonOf } from './json-values';
import { cellKeyOf } from './table-slots';
import { RESTRUCTURE_TABLE_META } from './table-structure-guard';

/**
 * A table's tracked property change in the editor: Word's one "Formatted Table" revision covers
 * every table, row, cell and grid change of the table. `prior` holds the node attributes from
 * before the first change of a change recorded here (Word keeps the first snapshot once); a change
 * read from a file keeps its revisions in `source` instead, by part.
 */
export interface TablePropertyRevision {
	id: string;
	author: string;
	date: string;
	prior?: TablePriorAttributes;
	source?: {
		table?: Revision;
		grid?: Revision;
		/** Cell revisions by the cell's source key (its first paragraph id). */
		cells?: Record<string, Revision>;
	};
}

/** The property attributes of a table, its rows and its cells, by position. */
export interface TablePriorAttributes {
	table: Record<string, unknown>;
	rows: Record<string, unknown>[];
	cells: Record<string, unknown>[][];
	/** What names each cell (`cellKeyOf`): rows and columns come and go while the change waits. */
	keys?: string[][];
}

/** Attributes that identify, structure or wrap a table rather than format it. */
const NOT_PROPERTIES = new Set([
	'id',
	'propertyRevision',
	'contentControl',
	'structureEditable',
	'restructurable',
	'inheritedCellMargins',
	'tablePropertiesKnown',
	'sourceCellKey',
	'sharedColumn',
	'sharedOmitted',
	'colspan',
	'rowspan',
	'continueKeys',
	// Bookkeeping: whether the cell's direct shading replaced the model's.
	'shadingEdited',
]);
/** Row property fields that are other revisions or controls, kept as they are on reject. */
const ROW_OWN = ['revision', 'contentControl', 'outerContentControls', 'formatRevision'] as const;

/** Row properties without the fields `priorRow` keeps, for comparing two snapshots. */
function comparable(attributes: TablePriorAttributes): TablePriorAttributes {
	const rows = attributes.rows.map((row) => {
		const properties = { ...((row.properties ?? {}) as Record<string, unknown>) };
		for (const key of ROW_OWN) delete properties[key];
		return { ...row, properties: Object.keys(properties).length ? properties : null };
	});
	return { table: attributes.table, rows, cells: attributes.cells };
}

const same = (a: unknown, b: unknown) => jsonOf(a ?? null) === jsonOf(b ?? null);

const propertiesOf = (node: Node): Record<string, unknown> =>
	Object.fromEntries(Object.entries(node.attrs).filter(([key]) => !NOT_PROPERTIES.has(key)));

export const tablePropertyRevisionOf = (node: Node): TablePropertyRevision | undefined =>
	node.type.name === 'table'
		? ((node.attrs.propertyRevision as TablePropertyRevision | null) ?? undefined)
		: undefined;

/** The property attributes of `table` and its rows and cells. */
export function tablePriorAttributes(table: Node): TablePriorAttributes {
	const rows: Record<string, unknown>[] = [];
	const cells: Record<string, unknown>[][] = [];
	const keys = table.children.map((row) => row.children.map(cellKeyOf));
	table.forEach((row) => {
		rows.push(structuredClone(propertiesOf(row)));
		const own: Record<string, unknown>[] = [];
		row.forEach((cell) => own.push(structuredClone(propertiesOf(cell))));
		cells.push(own);
	});
	return { table: structuredClone(propertiesOf(table)), rows, cells, keys };
}

/** What the columns of a table make of it and of its cells. */
const OF_COLUMNS = ['grid', 'layoutGrid', 'widthTwips', 'widthPercent'];
const withoutWidths = (attributes: Record<string, unknown>) =>
	Object.fromEntries(Object.entries(attributes).filter(([key]) => !OF_COLUMNS.includes(key)));
const columnsIn = (grid: unknown): number =>
	typeof grid === 'string' ? grid.split(',').length : 0;

/**
 * `prior` for the rows and cells `table` has now: those that came since have none, and one with
 * other columns keeps the widths it has.
 */
function priorFor(table: Node, prior: TablePriorAttributes): TablePriorAttributes {
	const now = table.children.map((row) => row.children.map(cellKeyOf));
	if (!prior.keys || same(prior.keys, now)) return prior;
	const places = new Map(
		prior.keys.flatMap((row, r) => row.map((key, c) => [key, [r, c] as const] as const)),
	);
	const sized = columnsIn(prior.table.grid) === columnsIn(table.attrs.grid);
	const own = (attributes: Record<string, unknown> = {}) =>
		sized ? attributes : withoutWidths(attributes);
	const placeOf = (key: string) => places.get(key) ?? [-1, -1];
	return {
		table: own(prior.table),
		rows: now.map(
			(keys) => prior.rows[placeOf(keys.find((key) => places.has(key)) ?? '')[0]] ?? {},
		),
		cells: now.map((keys) =>
			keys.map((key) => {
				const [row, cell] = placeOf(key);
				return own(prior.cells[row]?.[cell]);
			}),
		),
	};
}

/** `table`'s node with its rows and cells carrying `prior`'s attributes, for a model conversion. */
export function withPriorAttributes(table: Node, recorded: TablePriorAttributes): Node {
	const prior = priorFor(table, recorded);
	const rows: Node[] = [];
	table.forEach((row, _offset, rowIndex) => {
		const cells: Node[] = [];
		row.forEach((cell, _cellOffset, cellIndex) =>
			cells.push(
				cell.type.create(
					{ ...cell.attrs, ...prior.cells[rowIndex]?.[cellIndex] },
					cell.content,
					cell.marks,
				),
			),
		);
		rows.push(
			row.type.create({ ...row.attrs, ...priorRow(row, prior.rows[rowIndex]) }, cells, row.marks),
		);
	});
	return table.type.create({ ...table.attrs, ...prior.table }, rows, table.marks);
}

/** A row's prior attributes, keeping its own insertion, deletion and control as they are now. */
function priorRow(row: Node, prior: Record<string, unknown> | undefined): Record<string, unknown> {
	if (!prior || !('properties' in prior)) return {};
	const now = (row.attrs.properties ?? {}) as Record<string, unknown>;
	const before = { ...((prior.properties ?? {}) as Record<string, unknown>) };
	for (const key of ROW_OWN)
		if (now[key] === undefined) delete before[key];
		else before[key] = now[key];
	return { ...prior, properties: Object.keys(before).length ? before : null };
}

/** Writes `prior`'s attributes back onto the table at `pos` (a rejected recorded change). */
function restorePrior(tr: Transaction, pos: number, table: Node, recorded: TablePriorAttributes) {
	const prior = priorFor(table, recorded);
	const assign = (at: number, node: Node, attrs: Record<string, unknown>) => {
		for (const [key, value] of Object.entries(attrs))
			if (!same(node.attrs[key], value)) tr.setNodeAttribute(at, key, value);
	};
	assign(pos, table, prior.table);
	table.forEach((row, rowOffset, rowIndex) => {
		const rowPos = pos + 1 + rowOffset;
		assign(rowPos, row, priorRow(row, prior.rows[rowIndex]));
		row.forEach((cell, cellOffset, cellIndex) => {
			const attrs = prior.cells[rowIndex]?.[cellIndex];
			if (attrs) assign(rowPos + 1 + cellOffset, cell, attrs);
		});
	});
}

/**
 * Resolves a table's change in the host model too (the editor rebuilds some table properties from
 * it); for a change read from a file, whose prior properties only the model has, it also patches
 * the resolved properties onto the table at `pos`. Registered by the host per editor view.
 */
export type TableRevisionResolver = (
	tr: Transaction,
	pos: number,
	table: Node,
	mode: 'accept' | 'reject',
	revision: TablePropertyRevision,
) => void;

const resolvers = new WeakMap<object, TableRevisionResolver>();
/** Registers how `view` resolves table changes read from a file (keyed by the view object). */
export const setTableRevisionResolver = (view: object, resolver: TableRevisionResolver) =>
	resolvers.set(view, resolver);
export const tableRevisionResolver = (view: object) => resolvers.get(view);

/** Accepts or rejects the table change of the table at `pos`. */
export function resolveTablePropertyRevision(
	tr: Transaction,
	pos: number,
	mode: 'accept' | 'reject',
	resolver?: TableRevisionResolver,
): void {
	const table = tr.doc.nodeAt(pos);
	const revision = table && tablePropertyRevisionOf(table);
	if (!table || !revision) return;
	if (revision.prior && mode === 'reject') restorePrior(tr, pos, table, revision.prior);
	resolver?.(tr, pos, table, mode, revision);
	const after = tr.doc.nodeAt(pos);
	if (after && tablePropertyRevisionOf(after)) tr.setNodeAttribute(pos, 'propertyRevision', null);
	// Row revisions read from a file live in the row properties.
	after?.forEach((row, offset) => {
		const properties = row.attrs.properties as Record<string, unknown> | null;
		if (!properties?.formatRevision && !properties?.exceptionsRevision) return;
		const { formatRevision: _format, exceptionsRevision: _exceptions, ...rest } = properties;
		tr.setNodeAttribute(pos + 1 + offset, 'properties', Object.keys(rest).length ? rest : null);
	});
}

/** The tables of `doc` with a property change, at their positions. */
export function tablesWithPropertyRevisions(
	doc: Node,
): { pos: number; node: Node; revision: TablePropertyRevision }[] {
	const found: { pos: number; node: Node; revision: TablePropertyRevision }[] = [];
	doc.descendants((node, pos) => {
		const revision = tablePropertyRevisionOf(node);
		if (revision) found.push({ pos, node, revision });
		return node.type.name !== 'paragraph';
	});
	return found;
}

/**
 * Records table, row and cell formatting edits as the table's one "Formatted Table" revision,
 * keeping the attributes from before the first edit; the revision goes once every attribute is
 * back. Returns undefined when `steps` are not all attribute edits of tables, rows and cells.
 */
export function trackTableFormatting(
	steps: readonly Step[],
	oldState: EditorState,
	newState: EditorState,
	author: string,
	date: string,
	nextId: () => string,
): Transaction | null {
	if (!steps.length) return null;
	// Attribute steps keep every position, so each step's table is found in the old document.
	const tables = new Set<number>();
	for (const step of steps) {
		if (!(step instanceof AttrStep) || step.attr === 'propertyRevision') return null;
		const node = oldState.doc.nodeAt(step.pos);
		if (!node || !['table', 'tableRow', 'tableCell'].includes(node.type.name)) return null;
		if (node.type.name === 'table') {
			tables.add(step.pos);
			continue;
		}
		const $pos = oldState.doc.resolve(step.pos);
		let depth = $pos.depth;
		while (depth > 0 && $pos.node(depth).type.name !== 'table') depth--;
		if (depth <= 0) return null;
		tables.add($pos.before(depth));
	}
	const tr = newState.tr;
	for (const pos of tables) {
		const before = oldState.doc.nodeAt(pos);
		const after = newState.doc.nodeAt(pos);
		if (!before || !after || before.type.name !== 'table') continue;
		const existing = tablePropertyRevisionOf(before);
		// A change read from a file already holds Word's first snapshot.
		if (existing && !existing.prior) continue;
		const prior = existing?.prior ?? tablePriorAttributes(before);
		const now = tablePriorAttributes(after);
		const revision: TablePropertyRevision | null = same(comparable(prior), comparable(now))
			? null
			: (existing ?? { id: nextId(), author, date, prior });
		if (!same(revision, tablePropertyRevisionOf(after)))
			tr.setNodeAttribute(pos, 'propertyRevision', revision);
	}
	// The table can be in a cell of one with merged cells.
	return tr.docChanged ? tr.setMeta(RESTRUCTURE_TABLE_META, true) : null;
}
