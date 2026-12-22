// Saves what Get Data from a host added: the `connection` elements and one query table part per
// table (ECMA-376 Part 1, 18.13 External Data Connections and 18.12 Query Table Data).
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import { relativePartTarget } from '../../opc/clone-part-graph';
import { NS, buildXml, children, first, parseXml } from '../../xml/index';
import type { DataConnection, Table } from '../model';
import { RelationshipSet } from '../write/package-writer';
import type { SaveContext } from '../write/sheet-parts';
import { attrs, xstring, XML_HEADER } from '../write/xml-out';

const TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
export const CONNECTIONS_CONTENT_TYPE = `${TYPE}.connections+xml`;
const QUERY_CONTENT_TYPE = `${TYPE}.queryTable+xml`;

/**
 * Names no installed OLE DB provider, so another application can keep and list the connection but
 * not run it: only a host that knows its source can refresh the table.
 */
const PROVIDER = 'OOXML.HostData';

function connectionString(c: DataConnection): string {
	const source = c.source ? `;Data Source="${c.source.replaceAll('"', '""')}"` : '';
	return `Provider=${PROVIDER}${source}`;
}

function connectionXml(c: DataConnection, prefix: string): string {
	const head = attrs({
		id: c.id,
		interval: c.interval,
		name: xstring(c.name),
		description: xstring(c.description),
		type: c.type,
		refreshedVersion: 0,
		background: c.background ? true : undefined,
		refreshOnLoad: c.refreshOnLoad ? true : undefined,
		deleted: c.deleted ? true : undefined,
	});
	const db = attrs({ connection: xstring(connectionString(c)), command: xstring(c.name) });
	return `<${prefix}connection${head}><${prefix}dbPr${db}/></${prefix}connection>`;
}

const listXml = (added: readonly DataConnection[], prefix = ''): string =>
	added.map((c) => connectionXml(c, prefix)).join('');

export const newConnectionsXml = (added: readonly DataConnection[]): string =>
	`${XML_HEADER}<connections xmlns="${NS.x}">${listXml(added)}</connections>`;

/** Adds elements to an existing part and leaves every other byte alone. */
export function appendConnections(xml: string, added: readonly DataConnection[]): string {
	const root = parseXml(xml, { label: 'XLSX connections' }).documentElement;
	const prefix = root.prefix ? `${root.prefix}:` : '';
	const close = xml.lastIndexOf(`</${root.tagName}`);
	if (close < 0) throw new Error('The connection does not exist.');
	return xml.slice(0, close) + listXml(added, prefix) + xml.slice(close);
}

/** Gives the new table part its query table; returns the table XML that refers to it. */
export function writeTableQuery(
	ctx: SaveContext,
	table: Table,
	part: string,
	xml: string,
): string | undefined {
	const connection = ctx.workbook.dataConnections?.connections.find(
		(c) => c.added && c.id === table.hostQuery?.connectionId,
	);
	if (!connection) return undefined;
	const doc = parseXml(xml, { label: 'XLSX table' });
	const root = doc.documentElement;
	const list = first(root, 'tableColumns', NS.x);
	const nodes = list ? children(list, 'tableColumn', NS.x) : [];
	// Fields are in the provider's order, then the columns the user added.
	const order = nodes
		.map((node, i) => ({ node, column: table.columns[i] }))
		.sort((a, b) => (a.column?.queryField ?? Infinity) - (b.column?.queryField ?? Infinity) || 0);
	const fields = order.map(({ node, column }, i) => {
		const bound = column?.queryField !== undefined && !column.calculatedColumnFormula;
		node.setAttribute('uniqueName', String(i + 1));
		node.setAttribute('queryTableFieldId', String(i + 1));
		return `<queryTableField${attrs({
			id: i + 1,
			name: bound ? xstring(column.name) : undefined,
			dataBound: bound ? undefined : false,
			fillFormulas: column?.calculatedColumnFormula ? true : undefined,
			tableColumnId: node.getAttribute('id') ?? undefined,
		})}/>`;
	});
	root.setAttribute('tableType', 'queryTable');
	const head = attrs({
		name: xstring(table.name),
		backgroundRefresh: connection.background ? undefined : false,
		refreshOnLoad: connection.refreshOnLoad && !connection.deleted ? true : undefined,
		disableRefresh: connection.deleted ? true : undefined,
		connectionId: connection.id,
		autoFormatId: 16,
		applyNumberFormats: false,
		applyBorderFormats: false,
		applyFontFormats: false,
		applyPatternFormats: false,
		applyAlignmentFormats: false,
		applyWidthHeightFormats: false,
	});
	const query = ctx.writer.uniqueName((n) => `xl/queryTables/queryTable${n}.xml`, ctx.reserved);
	ctx.writer.add(
		query,
		`${XML_HEADER}<queryTable xmlns="${NS.x}"${head}><queryTableRefresh nextId="${fields.length + 1}">` +
			`<queryTableFields count="${fields.length}">${fields.join('')}</queryTableFields>` +
			'</queryTableRefresh></queryTable>',
		QUERY_CONTENT_TYPE,
	);
	const rels = new RelationshipSet();
	rels.add(RELATIONSHIP_TYPES.queryTable, relativePartTarget(part, query));
	ctx.writer.rels(part, rels);
	return buildXml(doc);
}
