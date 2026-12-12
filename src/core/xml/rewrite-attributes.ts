import { parseLiteDocument } from './lite-doc';
import { escapeAttr, type LiteAttr, type LiteElement } from './lite-node';
import { sourceOffsets } from './source-offsets';
import { xmlTagAttributes } from './tags';

/** Patch only the values of existing attributes. Preserve untouched markup,
 * including comments, namespace declarations, entity spelling and line ends.
 * A visitor returning false skips that element's descendants. */
export function rewriteXmlAttributes(
	xml: string,
	label: string,
	visit: (node: LiteElement, replace: (attr: LiteAttr, value: string) => void) => void | false,
): string | undefined {
	const doc = parseLiteDocument(xml, { label, recordSpans: true });
	const offsets = sourceOffsets(xml, doc.source);
	if (!offsets) throw new Error(`Cannot locate original ${label} markup.`);
	const pending = [doc.documentElement];
	const out: string[] = [];
	let cursor = 0;
	const changes = new Map<string, string>();
	const replace = (attr: LiteAttr, value: string) => {
		if (attr.value !== value) changes.set(attr.name, value);
	};
	while (pending.length) {
		const node = pending.pop()!;
		const descend = visit(node, replace) !== false;
		if (changes.size) {
			const from = offsets.start(node.sourceStart!) + 1 + node.tagName.length;
			const end = offsets.end(node.innerStart!) - 1;
			const raw = xml.slice(from, xml[end - 1] === '/' ? end - 1 : end);
			const parsed = xmlTagAttributes(raw, (name, start, after) => {
				const value = changes.get(name);
				if (value === undefined) return;
				const quote = raw[after - 1]!;
				const open = raw.indexOf(quote, start + name.length);
				if (open < 0 || open >= after - 1 || cursor > from + open)
					throw new Error(`Cannot locate ${label} attribute ${name}.`);
				const escaped = escapeAttr(value);
				out.push(
					xml.slice(cursor, from + open + 1),
					quote === "'" ? escaped.replace(/'/g, '&apos;') : escaped,
				);
				cursor = from + after - 1;
				changes.delete(name);
			});
			if (!parsed || changes.size) throw new Error(`Cannot safely rewrite ${label} attributes.`);
		}
		if (descend) {
			for (let i = node.childNodes.length - 1; i >= 0; i--) {
				const child = node.childNodes[i]!;
				if (typeof child !== 'string') pending.push(child);
			}
		}
	}
	if (!cursor) return undefined;
	out.push(xml.slice(cursor));
	return out.join('');
}
