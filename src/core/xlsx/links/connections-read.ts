// Reads the data connections of a package (`xl/connections.xml`) and the query tables that use
// them. Power Query queries are listed by name only: their M script is carried untouched and runs
// only in Excel.
import { elements, parseXml } from '../../xml/index';
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import type { ConnectionKind, DataConnection, Workbook } from '../model';
import { SourceIndex } from '../read/source-index';
import { att, boolAttr, numAttr } from '../read/xml-util';

export const MAX_CONNECTIONS = 2_000;
const MAX_PART_BYTES = 16 * 1024 * 1024;

const KINDS: Record<number, ConnectionKind> = {
	1: 'odbc',
	2: 'dao',
	3: 'web',
	4: 'web',
	5: 'oledb',
	6: 'text',
	7: 'ado',
	8: 'dsp',
	100: 'database',
};

/** A `key=value;` setting of an OLE DB connection string, case-insensitive. */
function setting(connection: string, key: string): string | undefined {
	const match = new RegExp(`(?:^|;)\\s*${key}\\s*=\\s*("[^"]*"|[^;]*)`, 'i').exec(connection);
	return match?.[1]?.replace(/^"|"$/g, '');
}

// Per package; a clone of the workbook simply reads again.
const memo = new WeakMap<object, readonly DataConnection[]>();

/** The query tables of the package, keyed by the id of the connection they use. */
function queryTablesByConnection(source: SourceIndex): Map<number, string[]> {
	const out = new Map<number, string[]>();
	const add = (part: string): void => {
		const xml = source.text(part);
		const id = /<queryTable\b[^>]*\bconnectionId="(\d+)"/.exec(xml ?? '')?.[1];
		const name = /<queryTable\b[^>]*\bname="([^"]*)"/.exec(xml ?? '')?.[1] ?? part;
		if (id !== undefined) out.set(Number(id), [...(out.get(Number(id)) ?? []), name]);
	};
	for (const part of source.parts.keys()) {
		if (/^xl\/queryTables\/[^/]+\.xml$/i.test(part)) add(part);
	}
	return out;
}

/** Ids of the connections a PivotTable cache reads (`cacheSource connectionId`). */
function pivotCacheConnections(source: SourceIndex): Set<number> {
	const out = new Set<number>();
	for (const part of source.parts.keys()) {
		if (!/^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/i.test(part)) continue;
		const xml = source.text(part) ?? '';
		const id = /<(?:\w+:)?cacheSource\b[^>]*\bconnectionId="(\d+)"/.exec(xml)?.[1];
		if (id !== undefined) out.add(Number(id));
	}
	return out;
}

/** The connections of the loaded package, ignoring edits (see {@link connectionsOf}). */
export function readConnections(workbook: Workbook): readonly DataConnection[] {
	const parts = workbook.source?.parts;
	if (!parts) return [];
	const known = memo.get(parts);
	if (known) return known;
	const source = new SourceIndex(parts, workbook.source?.archive);
	const book = source.workbookPart();
	const part = book ? source.targetOfType(book, RELATIONSHIP_TYPES.connections) : undefined;
	const list: DataConnection[] = [];
	const xml = part && (source.byteLength(part) ?? 0) <= MAX_PART_BYTES ? source.text(part) : '';
	if (xml) {
		try {
			const users = queryTablesByConnection(source);
			const pivots = pivotCacheConnections(source);
			const root = parseXml(xml, { label: 'XLSX connections' }).documentElement;
			for (const item of elements(root)) {
				if (item.localName !== 'connection' || list.length >= MAX_CONNECTIONS) continue;
				const id = numAttr(item, 'id');
				if (id === undefined) continue;
				const type = numAttr(item, 'type') ?? 0;
				const name = att(item, 'name') ?? `Connection${id}`;
				const db = elements(item).find((e) => e.localName === 'dbPr');
				const text = elements(item).find((e) => e.localName === 'textPr');
				const web = elements(item).find((e) => e.localName === 'webPr');
				const string = att(db, 'connection') ?? '';
				const powerQuery = /Microsoft\.Mashup\.OleDb/i.test(string);
				const connection: DataConnection = {
					id,
					name,
					kind: KINDS[type] ?? 'unknown',
					type,
					refreshOnLoad: boolAttr(item, 'refreshOnLoad', false),
					background: boolAttr(item, 'background', false),
					queryTables: users.get(id) ?? [],
				};
				const description = att(item, 'description');
				if (description) connection.description = description;
				if (powerQuery) {
					connection.powerQuery = true;
					const query = setting(string, 'Location');
					if (query) connection.queryName = query;
				}
				const src = att(text, 'sourceFile') ?? att(web, 'url') ?? setting(string, 'Data Source');
				if (src && src !== '$Workbook$') connection.source = src;
				const interval = numAttr(item, 'interval');
				if (interval && interval > 0) connection.interval = interval;
				if (boolAttr(item, 'deleted', false)) connection.deleted = true;
				if (pivots.has(id) || type === 102 || name === 'ThisWorkbookDataModel')
					connection.usedElsewhere = true;
				list.push(connection);
			}
		} catch {
			// An unreadable connections part lists nothing; the part is carried unchanged.
		}
	}
	memo.set(parts, list);
	return list;
}

/** The connections as they stand, deleted ones left out. */
export const connectionsOf = (workbook: Workbook): readonly DataConnection[] =>
	(workbook.dataConnections?.connections ?? readConnections(workbook)).filter((c) => !c.deleted);
