// Saving edited connections: the `connection` elements of `xl/connections.xml` are patched in
// place (everything the model does not own, including `dbPr`, `textPr` and Power Query commands,
// stays byte for byte) and the query tables that use an edited connection follow it.
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import { elements, NS, parseReadOnlyXml } from '../../xml/index';
import { xmlTagSpans } from '../../xml/tags';
import { isQueryPart, queryRoot } from './connections-read';
import type { DataConnection, Workbook } from '../model';
import { appendConnections, newConnectionsXml } from './host-query-write';
import { queryTargets } from './query-targets';
import { patchQuerySettings, patchTag, type AttrValue } from './query-settings';
import type { SourceIndex } from '../read/source-index';
import type { PackageWriter } from '../write/package-writer';
import { xstring } from '../write/xml-out';

const attrsOf = (c: DataConnection): Record<string, AttrValue> => ({
	name: xstring(c.name),
	description: c.deleted ? undefined : xstring(c.description),
	interval: c.interval === undefined ? undefined : String(c.interval),
	refreshOnLoad: c.refreshOnLoad ? '1' : undefined,
	background: c.background ? '1' : undefined,
	deleted: c.deleted ? '1' : undefined,
});

/** Excel empties the command of a deleted connection and has to repair a file that keeps it. */
const EMPTY_COMMAND = {
	connection: '',
	command: '',
	commandType: undefined,
	serverCommand: undefined,
};

/** `connections.xml` with the edits applied; `empty` when no connection element is left. */
export function patchConnectionsXml(
	xml: string,
	workbook: Workbook,
): { xml: string; empty: boolean } {
	const state = workbook.dataConnections;
	if (!state) return { xml, empty: false };
	const byId = new Map(state.connections.map((c) => [c.id, c]));
	const gone = unusedDeleted(workbook).filter((c) => !c.added);
	const removed = new Set([...state.removedIds, ...gone.map((c) => c.id)]);
	const root = parseReadOnlyXml(xml).documentElement;
	if (root.localName !== 'connections' || root.namespaceURI !== NS.x)
		throw new Error('The connection does not exist.');
	const children = elements(root);
	const seen = new Set<number>();
	const expected = new Set([
		...removed,
		...state.connections.filter((c) => c.changed).map((c) => c.id),
	]);
	let kept = 0;
	let depth = 0;
	let child = 0;
	let copied = 0;
	let removing = false;
	let emptying = false;
	let out = '';
	for (const { tag, start, end } of xmlTagSpans(xml)) {
		if (tag.closing) {
			depth--;
			if (depth === 1 && removing) {
				copied = end;
				removing = false;
			}
			continue;
		}
		const direct = depth === 1;
		if (emptying && depth === 2 && tag.name.split(':').pop() === 'dbPr') {
			out += xml.slice(copied, start) + patchTag(xml.slice(start, end), EMPTY_COMMAND);
			copied = end;
		}
		if (!tag.selfClosing) depth++;
		if (!direct) continue;
		const node = children[child++];
		if (!node || node.tagName !== tag.name) throw new Error('The connection does not exist.');
		if (node.localName !== 'connection' || node.namespaceURI !== root.namespaceURI) continue;
		const id = Number(node.getAttribute('id'));
		if (expected.has(id) && seen.has(id)) throw new Error('The connection does not exist.');
		seen.add(id);
		if (removed.has(id)) {
			out += xml.slice(copied, start);
			copied = end;
			removing = !tag.selfClosing;
			continue;
		}
		kept++;
		const connection = byId.get(id);
		emptying = !!connection?.changed && !!connection.deleted;
		if (!connection?.changed) continue;
		const values = attrsOf(connection);
		const patch: Record<string, AttrValue> = connection.editedFields
			? Object.fromEntries(connection.editedFields.map((key) => [key, values[key]]))
			: values;
		if (connection.deleted) patch.description = undefined;
		out += xml.slice(copied, start) + patchTag(xml.slice(start, end), patch);
		copied = end;
	}
	if (removing || child !== children.length || [...expected].some((id) => !seen.has(id)))
		throw new Error('The connection does not exist.');
	return { xml: out + xml.slice(copied), empty: kept === 0 && removed.size > 0 };
}

/** Deleted connections whose query tables are gone too: Excel leaves them out of the file. */
const unusedDeleted = (workbook: Workbook): DataConnection[] =>
	(workbook.dataConnections?.connections ?? []).filter(
		(c) => c.deleted && !c.usedElsewhere && !queryTargets(workbook, c.id).length,
	);

/** What the save does about the connections part. */
export interface ConnectionsPlan {
	part: string;
	xml: string;
	/** Every connection was removed: the part and its relationship are left out. */
	empty: boolean;
	/** The package had no connections part: the workbook gets a relationship to this one. */
	created?: true;
}

export function planConnections(
	workbook: Workbook,
	source: SourceIndex | undefined,
	bookPart: string | undefined,
): ConnectionsPlan | undefined {
	if (!workbook.dataConnections) return undefined;
	const part =
		source && bookPart ? source.targetOfType(bookPart, RELATIONSHIP_TYPES.connections) : undefined;
	const { connections, removedIds } = workbook.dataConnections;
	const unused = new Set(unusedDeleted(workbook));
	const added = connections.filter((c) => c.added && !unused.has(c));
	if (added.length && !part) {
		const name = 'xl/connections.xml';
		if (source?.has(name)) throw new Error('The connection does not exist.');
		return { part: name, xml: newConnectionsXml(added), empty: false, created: true };
	}
	if (!source || !bookPart) return undefined;
	// Every connection was made and deleted in this session.
	if (!part && !removedIds.length && connections.every((c) => c.added)) return undefined;
	const xml = part ? source.text(part) : undefined;
	if (!part || xml === undefined) throw new Error('The connection does not exist.');
	const plan = patchConnectionsXml(xml, workbook);
	if (added.length) return { part, xml: appendConnections(plan.xml, added), empty: false };
	if (plan.empty && source.rels(part).size)
		throw new Error(
			'Another part of this workbook depends on this connection. Keep its name and connection settings.',
		);
	return { part, ...plan };
}

/** Rewrites the query tables of edited connections (`refreshOnLoad`, `backgroundRefresh`). */
export function writeQueryTables(
	writer: PackageWriter,
	workbook: Workbook,
	source: SourceIndex | undefined,
): void {
	const changed = new Map(
		(workbook.dataConnections?.connections ?? []).filter((c) => c.changed).map((c) => [c.id, c]),
	);
	if (!source || !changed.size) return;
	for (const part of source.parts.keys()) {
		if (!writer.has(part) || !isQueryPart(source, part)) continue;
		const query = queryRoot(source, part);
		if (!query) continue;
		const { xml, id } = query;
		const connection = changed.get(id);
		if (!connection) continue;
		const updated = patchQuerySettings(xml, connection);
		if (updated !== xml) writer.add(part, updated, source.contentType(part));
	}
}
