// Saving edited connections: the `connection` elements of `xl/connections.xml` are patched in
// place (everything the model does not own, including `dbPr`, `textPr` and Power Query commands,
// stays byte for byte) and the query tables that use an edited connection follow it.
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import type { DataConnection, Workbook } from '../model';
import type { SourceIndex } from '../read/source-index';
import type { PackageWriter } from '../write/package-writer';
import { escapeAttr } from '../write/xml-out';

type AttrValue = string | undefined;

/** Sets or removes attributes on the first start tag of `xml` that begins at `from`. */
function patchTag(tag: string, values: Record<string, AttrValue>): string {
	const selfClosing = tag.endsWith('/>');
	let body = tag.slice(0, selfClosing ? -2 : -1);
	for (const name of Object.keys(values))
		body = body.replace(new RegExp(`\\s${name.replace(':', '\\:')}="[^"]*"`), '');
	const added = Object.entries(values)
		.filter((entry): entry is [string, string] => entry[1] !== undefined)
		.map(([name, value]) => ` ${name}="${escapeAttr(value)}"`)
		.join('');
	return `${body.trimEnd()}${added}${selfClosing ? '/>' : '>'}`;
}

const attrsOf = (c: DataConnection): Record<string, AttrValue> => ({
	name: c.name,
	description: c.description,
	interval: c.interval === undefined ? undefined : String(c.interval),
	refreshOnLoad: c.refreshOnLoad ? '1' : undefined,
	background: c.background ? '1' : undefined,
	deleted: c.deleted ? '1' : undefined,
});

/** `connections.xml` with the edits applied; `empty` when no connection element is left. */
export function patchConnectionsXml(
	xml: string,
	workbook: Workbook,
): { xml: string; empty: boolean } {
	const state = workbook.dataConnections;
	if (!state) return { xml, empty: false };
	const byId = new Map(state.connections.map((c) => [c.id, c]));
	const removed = new Set(state.removedIds);
	let kept = 0;
	const out = xml.replace(
		/<((?:\w+:)?)connection\b[^>]*?(\/>|>[\s\S]*?<\/\1connection>)/g,
		(whole) => {
			const startEnd = whole.indexOf('>') + 1;
			const start = whole.slice(0, startEnd);
			const id = Number(/\bid="(\d+)"/.exec(start)?.[1]);
			if (removed.has(id)) return '';
			kept++;
			const c = byId.get(id);
			return c?.changed ? patchTag(start, attrsOf(c)) + whole.slice(startEnd) : whole;
		},
	);
	return { xml: out, empty: kept === 0 };
}

/** What the save does about the connections part. */
export interface ConnectionsPlan {
	part: string;
	xml: string;
	/** Every connection was removed: the part and its relationship are left out. */
	empty: boolean;
}

export function planConnections(
	workbook: Workbook,
	source: SourceIndex | undefined,
	bookPart: string | undefined,
): ConnectionsPlan | undefined {
	if (!workbook.dataConnections || !source || !bookPart) return undefined;
	const part = source.targetOfType(bookPart, RELATIONSHIP_TYPES.connections);
	const xml = part ? source.text(part) : undefined;
	if (!part || xml === undefined) return undefined;
	return { part, ...patchConnectionsXml(xml, workbook) };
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
		if (!/^xl\/queryTables\/[^/]+\.xml$/i.test(part)) continue;
		const xml = source.text(part);
		const tag = xml ? /<(?:\w+:)?queryTable\b[^>]*>/.exec(xml) : null;
		const connection = changed.get(Number(/\bconnectionId="(\d+)"/.exec(tag?.[0] ?? '')?.[1]));
		if (!xml || !tag || !connection) continue;
		const next = patchTag(tag[0], {
			refreshOnLoad: connection.refreshOnLoad ? '1' : undefined,
			backgroundRefresh: connection.background ? undefined : '0',
		});
		writer.add(
			part,
			xml.replace(tag[0], () => next),
			source.contentType(part),
		);
	}
}
