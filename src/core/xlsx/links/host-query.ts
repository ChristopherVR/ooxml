// Get Data from a host that names a connection: the new table remembers it, so the host can refresh
// the table later. Nothing is requested here; the connection only describes what the host said.
import { EDIT_CONTEXT } from '../edit/context-key';
import type { EditContext } from '../edit/context';
import type { EditSession } from '../edit/types';
import type { GetDataTable } from '../../embedding/data-sources';
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import type { DataConnection, Table, Workbook } from '../model';
import { SourceIndex } from '../read/source-index';
import { MAX_CONNECTIONS, readConnections } from './connections-read';

const MAX_SOURCE = 2_048;
const MAX_DESCRIPTION = 4_096;
/** Characters a connection string cannot hold. */
// eslint-disable-next-line no-control-regex
const CONTROL = /[\u0000-\u001f\u007f]/;

const text = (value: unknown, max: number): string =>
	typeof value === 'string' && !CONTROL.test(value) ? value.trim().slice(0, max) : '';

/**
 * The connection to add for what the host described, or undefined when it cannot be saved: it has
 * no usable name, its source would be cut, or the workbook's own connections are unreadable.
 */
export function hostConnection(
	workbook: Workbook,
	asked: NonNullable<GetDataTable['connection']>,
): DataConnection | undefined {
	const wanted = text(asked.name, 240);
	const source = asked.source === undefined ? '' : text(asked.source, MAX_SOURCE + 1);
	if (!wanted || source.length > MAX_SOURCE || (asked.source && !source)) return undefined;
	const state = workbook.dataConnections;
	const saved = readConnections(workbook);
	const all = [...saved, ...(state?.connections ?? [])];
	if (all.length >= MAX_CONNECTIONS || (!saved.length && hasConnectionsPart(workbook)))
		return undefined;
	const names = new Set(all.map((c) => c.name.toLowerCase()));
	let name = wanted;
	for (let n = 2; names.has(name.toLowerCase()); n++) name = `${wanted} ${n}`;
	const id = Math.max(0, ...all.map((c) => c.id), ...(state?.removedIds ?? [])) + 1;
	const description = text(asked.description, MAX_DESCRIPTION);
	return {
		id,
		name,
		...(description && { description }),
		kind: 'oledb',
		type: 5,
		...(source && { source }),
		refreshOnLoad: false,
		background: false,
		added: true,
		queryTables: [],
	};
}

/** A part whose connections could not be listed is carried as it is, never added to. */
function hasConnectionsPart(workbook: Workbook): boolean {
	const parts = workbook.source?.parts;
	if (!parts) return false;
	const source = new SourceIndex(parts, workbook.source?.archive);
	const book = source.workbookPart();
	return (
		source.has('xl/connections.xml') ||
		(!!book && !!source.targetOfType(book, RELATIONSHIP_TYPES.connections))
	);
}

/** Binds the new table to `connection`; part of the caller's undo step. */
export function saveConnection(
	session: EditSession,
	sheet: number,
	table: Table,
	connection: DataConnection,
): void {
	const ctx = (session as unknown as Record<symbol, EditContext | undefined>)[EDIT_CONTEXT];
	if (!ctx) return;
	const { workbook } = ctx;
	ctx.run('Get data', 'annotations', [{ kind: 'sheet', sheet }, { kind: 'meta' }], () => {
		const state = workbook.dataConnections ?? {
			connections: readConnections(workbook),
			removedIds: [],
		};
		workbook.dataConnections = {
			...state,
			connections: [...state.connections, { ...connection, queryTables: [table.name] }],
		};
		table.hostQuery = { connectionId: connection.id };
		table.columns = table.columns.map((column, i) => ({ ...column, queryField: i }));
	});
}
