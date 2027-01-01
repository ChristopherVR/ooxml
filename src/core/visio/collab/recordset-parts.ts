// Only the package layout the data editor writes participates. Never use a path from the
// room as an arbitrary write target, or follow an external relationship or connection.
import { DATA_CONNECTIONS_TYPE } from '../data-connections';
import { DATA_RECORDSET_TYPE, DATA_RECORDSETS_TYPE, VISIO_DATA_LIMITS } from '../data-recordsets';
import { VISIO_NS } from '../sheet';
import {
	CONTENT_TYPES,
	REL_NS,
	decoder,
	encoder,
	fromBase64,
	toBase64,
	parseRelationships,
	relsPathOf,
	declaredType,
	withOverrides,
	stripOverrides,
} from './package';
import { setAttr } from './read-shapes';
import { attrOf, openOf, scanContainer, openRoot } from './scan';

const dir = 'visio/data/';
export const RECORDSETS = dir + 'recordsets.xml';
const connections = dir + 'connections.xml';
const relationships = relsPathOf(RECORDSETS);
const documentRels = 'visio/_rels/document.xml.rels';
const rel = 'http://schemas.microsoft.com/visio/2010/relationships/';
const cacheName = /^data[1-9]\d{0,8}\.xml$/;
const number = /^[1-9]\d{0,8}$/;

export interface TablePart {
	xml: string;
	cache: string;
	name: string;
	connection: string;
}

const child = (xml: string, parent: string, name: string) =>
	scanContainer(xml, parent)?.children.filter((s) => s.name === name) ?? [];

function idOf(xml: string) {
	const id = attrOf(openOf(xml), 'ID');
	return id && number.test(id) ? id : undefined;
}

function reference(xml: string) {
	const targets = child(xml, 'DataRecordSet', 'Rel');
	if (targets.length !== 1) return;
	const { start, openEnd } = targets[0]!;
	const open = xml.slice(start, openEnd);
	const id = attrOf(open, 'r:id');
	if (id && /^rId[\w.-]{1,64}$/.test(id)) return { start, openEnd, open, id };
}

export function tableId({ xml, name, connection }: TablePart) {
	if (!cacheName.test(name) || !reference(xml)) return;
	const source = attrOf(openOf(xml), 'ConnectionID');
	if (source ? !connection || idOf(connection) !== source : connection) return;
	return idOf(xml);
}

/** Definitions with the RowMaps already removed. Nonstandard layouts stay with the part reader. */
export function tableParts(xml: string, parts: Map<string, Uint8Array>) {
	const result = new Map<string, TablePart>();
	const targets = parseRelationships(decoder.decode(parts.get(relationships)));
	const sources = decoder.decode(parts.get(connections));
	const bySource = new Map<string, string>();
	for (const span of child(sources, 'DataConnections', 'DataConnection')) {
		const item = sources.slice(span.start, span.end);
		const id = idOf(item);
		if (!id || bySource.has(id) || bySource.size >= VISIO_DATA_LIMITS.maxRecordsets) return;
		bySource.set(id, item);
	}
	const used = new Set<string>();
	const names = new Set<string>();
	const sets = child(xml, 'DataRecordSets', 'DataRecordSet');
	if (!sets.length || sets.length > VISIO_DATA_LIMITS.maxRecordsets) return;
	for (const span of sets) {
		const set = xml.slice(span.start, span.end);
		const ref = reference(set);
		const target = targets.find((t) => t.id === ref?.id);
		if (
			!target ||
			target.external ||
			target.type !== rel + 'recordset' ||
			!cacheName.test(target.target) ||
			names.has(target.target)
		)
			return;
		const data = parts.get(dir + target.target);
		if (!data) return;
		names.add(target.target);
		const source = attrOf(openOf(set), 'ConnectionID');
		const connection = source ? bySource.get(source) : '';
		if (source) used.add(source);
		if (connection === undefined) return;
		const entry = { xml: set, cache: toBase64(data), name: target.target, connection };
		const id = tableId(entry);
		if (!id || result.has(id)) return;
		result.set(id, entry);
	}
	// Preserve unmanaged relationships and connections by keeping these layouts whole.
	if (used.size !== bySource.size || targets.length !== result.size) return;
	return result;
}

// Splice the generated children back into their original shell without dropping extension XML.
function replace(xml: string, parent: string, name: string, items: string[], next?: number) {
	const opened = openRoot(xml);
	const box = scanContainer(opened, parent);
	if (!box) throw new Error('Invalid shared data part.');
	let from = box.openEnd,
		index = 0;
	let out = opened.slice(0, from);
	if (next && Number(attrOf(out, 'NextID')) < next) out = setAttr(out, 'NextID', String(next));
	for (const span of box.children) {
		if (span.name !== name) continue;
		out += opened.slice(from, span.start) + (items[index++] ?? '');
		from = span.end;
	}
	return (
		out +
		opened.slice(from, box.closeStart) +
		items.slice(index).join('') +
		opened.slice(box.closeStart)
	);
}

const shell = (name: string) => `<${name} xmlns="${VISIO_NS}" xmlns:r="${REL_NS}" NextID="1"/>`;
const emptyRels =
	'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>';
const get = (parts: Map<string, string>, path: string) =>
	decoder.decode(fromBase64(parts.get(path) ?? ''));
const put = (parts: Map<string, string>, path: string, xml: string) =>
	parts.set(path, toBase64(encoder.encode(xml)));

/** Make cache names, relationship IDs and source connection numbers unique in final table order.
 * The numbered table returned here is also the baseline for the next local write. */
export function rebuildTables(
	parts: Map<string, string>,
	tables: Map<string, { entry: TablePart }>,
) {
	let types = get(parts, CONTENT_TYPES);
	let doc = get(parts, documentRels);
	const declare = (path: string, type: string) => {
		if (declaredType(types, path)?.type !== type)
			types = withOverrides(stripOverrides(types, [], new Set([path])), type, [path]);
	};
	const relate = (name: string, path: string) => {
		const refs = parseRelationships(doc);
		if (refs.some((r) => r.type === rel + name)) return;
		let i = 1;
		while (refs.some((r) => r.id === 'rIdData' + i)) i++;
		const open = openRoot(doc);
		const close = open.lastIndexOf('</');
		doc =
			open.slice(0, close) +
			`<Relationship Id="rIdData${i}" Type="${rel + name}" Target="/${path}"/>` +
			open.slice(close);
	};
	const raw = get(parts, relationships) || emptyRels;
	const previous = parseRelationships(raw);
	const managed = new Set(
		previous
			.filter((r) => !r.external && r.type === rel + 'recordset' && cacheName.test(r.target))
			.map((r) => dir + r.target),
	);
	const other = previous.filter(
		(r) => r.external || r.type !== rel + 'recordset' || !cacheName.test(r.target),
	);
	const occupied = new Set(
		[...parts.keys()].filter((p) => !managed.has(p)).map((p) => p.toLowerCase()),
	);
	const ids = new Set(other.map((r) => r.id));
	const refs = other.map((r) => r.text);
	const definitions: string[] = [];
	const sources = get(parts, connections) || shell('DataConnections');
	const byConnection = new Map<string, string>();
	const sourceXml: string[] = [];
	let next = 1,
		nextSource = 1,
		free = 1,
		freeRel = 1;
	for (const [id, { entry }] of tables) {
		next = Math.max(next, Number(id) + 1);
		const ref = reference(entry.xml)!;
		let rid = ref.id;
		while (ids.has(rid)) rid = 'rId' + freeRel++;
		ids.add(rid);
		let name = entry.name;
		while (occupied.has(dir + name)) name = 'data' + free++ + '.xml';
		entry.name = name;
		occupied.add(dir + name);
		managed.delete(dir + name);
		parts.set(dir + name, entry.cache);
		declare(dir + name, DATA_RECORDSET_TYPE);
		refs.push(
			previous.find(
				(r) => r.id === rid && r.target === name && !r.external && r.type === rel + 'recordset',
			)?.text ?? `<Relationship Id="${rid}" Type="${rel}recordset" Target="${name}"/>`,
		);
		const xml =
			entry.xml.slice(0, ref.start) + setAttr(ref.open, 'r:id', rid) + entry.xml.slice(ref.openEnd);
		entry.xml = setAttr(xml, 'ID', id);
		if (entry.connection) {
			const source = setAttr(entry.connection, 'ID', '');
			let number = byConnection.get(source);
			if (!number) {
				number = idOf(entry.connection)!;
				if ([...byConnection.values()].includes(number)) number = String(nextSource);
				nextSource = Math.max(nextSource, Number(number) + 1);
				byConnection.set(source, number);
				sourceXml.push(setAttr(entry.connection, 'ID', number));
			}
			entry.connection = setAttr(entry.connection, 'ID', number);
			entry.xml = setAttr(entry.xml, 'ConnectionID', number);
		}
		definitions.push(entry.xml);
	}
	for (const path of managed) parts.delete(path);
	if (managed.size) types = stripOverrides(types, [], managed);
	const root = get(parts, RECORDSETS) || shell('DataRecordSets');
	put(parts, RECORDSETS, replace(root, 'DataRecordSets', 'DataRecordSet', definitions, next));
	put(parts, relationships, replace(raw, 'Relationships', 'Relationship', refs));
	declare(RECORDSETS, DATA_RECORDSETS_TYPE);
	relate('recordsets', RECORDSETS);
	if (sourceXml.length) {
		put(
			parts,
			connections,
			replace(sources, 'DataConnections', 'DataConnection', sourceXml, nextSource),
		);
		declare(connections, DATA_CONNECTIONS_TYPE);
		relate('connections', connections);
	}
	put(parts, documentRels, doc);
	put(parts, CONTENT_TYPES, types);
}
