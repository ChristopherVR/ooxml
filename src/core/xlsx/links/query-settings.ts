// The refresh settings a query table takes from its edited connection. Kept apart from the
// connection writers, which a save loads only when the workbook has such edits.
import { xmlTagAttributes, xmlTagSpans } from '../../xml/tags';
import type { DataConnection } from '../model';
import { escapeAttr } from '../write/xml-out';

export type AttrValue = string | undefined;

/** Consume each whole quoted value before looking for another attribute.
 * A command or a description can itself contain text like background="1". */
export function patchTag(tag: string, values: Record<string, AttrValue>): string {
	const selfClosing = tag.endsWith('/>');
	const body = tag.slice(0, selfClosing ? -2 : -1);
	const start = body.search(/[\t\n\r ]/);
	let kept = start < 0 ? body : body.slice(0, start);
	if (start >= 0) {
		const attributes = body.slice(start);
		let last = 0;
		const parsed = xmlTagAttributes(attributes, (name, _from, end) => {
			if (!Object.hasOwn(values, name)) kept += attributes.slice(last, end);
			last = end;
		});
		if (!parsed) throw new Error('The connection does not exist.');
	}
	const added = Object.entries(values)
		.filter((entry): entry is [string, string] => entry[1] !== undefined)
		.map(([name, value]) => ` ${name}="${escapeAttr(value)}"`)
		.join('');
	return `${kept}${added}${selfClosing ? '/>' : '>'}`;
}

/** Both the original and any copies of a query follow the same connection changes. */
export function patchQuerySettings(xml: string, connection: DataConnection): string {
	const span = xmlTagSpans(xml).next().value;
	if (!span || !connection.changed) return xml;
	const fields = connection.editedFields;
	const values: Record<string, AttrValue> = {};
	if (connection.deleted || !fields || fields.includes('refreshOnLoad'))
		values.refreshOnLoad = connection.refreshOnLoad && !connection.deleted ? '1' : undefined;
	if (!fields || fields.includes('background'))
		values.backgroundRefresh = connection.background ? undefined : '0';
	if (connection.deleted) values.disableRefresh = '1';
	if (!Object.keys(values).length) return xml;
	const next = patchTag(xml.slice(span.start, span.end), values);
	return xml.slice(0, span.start) + next + xml.slice(span.end);
}
