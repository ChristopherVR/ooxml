import { mergeTextThreeWay } from '../../text/merge-three-way';
import { decodeXmlEntities } from '../../xml/lite-doc';
import { escapeText } from '../../xml/lite-node';
import { scanContainer } from './scan';

/** The words of a label between its exact run markers. Nested markup needs a separate resolution. */
function runs(xml: string) {
	const span = scanContainer(xml, 'Text');
	if (!span || span.start || span.end !== xml.length || span.selfClosing) return;
	const tags = [xml.slice(0, span.openEnd)];
	const text: string[] = [];
	let start = span.openEnd;
	for (const child of span.children) {
		if (!['cp', 'pp', 'tp'].includes(child.name) || !child.selfClosing) return;
		text.push(xml.slice(start, child.start));
		tags.push(xml.slice(child.start, child.end));
		start = child.end;
	}
	text.push(xml.slice(start, span.closeStart));
	tags.push(xml.slice(span.closeStart));
	if (text.some((part) => part.includes('<'))) return;
	return { tags, text };
}

/** What a label says: its words and the fields in it, without markup. */
export const labelText = (xml: string): string =>
	(
		decodeXmlEntities(
			xml
				.split('<')
				.map((part, i) => (i ? part.slice(part.indexOf('>') + 1) : part))
				.join(''),
		) ?? ''
	).trimEnd();

/** Independent changes in the same shape's label can merge without flattening its formatting. */
export function mergeLabel(base: string, local: string, remote: string): string | undefined {
	const b = runs(base);
	const l = runs(local);
	const r = runs(remote);
	if (!b || !l || !r || b.tags.length !== l.tags.length || b.tags.length !== r.tags.length) return;
	let xml = '';
	for (const [i, tag] of b.tags.entries()) {
		if (l.tags[i] !== tag || r.tags[i] !== tag) return;
		xml += tag;
		if (i === b.text.length) break;
		const before = b.text[i]!;
		const left = l.text[i]!;
		const right = r.text[i]!;
		if (left === right || before === right) xml += left;
		else if (before === left) xml += right;
		else {
			const a = decodeXmlEntities(before);
			const x = decodeXmlEntities(left);
			const y = decodeXmlEntities(right);
			if (a === undefined || x === undefined || y === undefined) return;
			const result = mergeTextThreeWay(a, x, y, { rejectInsertionTies: true });
			if (result.status !== 'merged') return;
			xml += escapeText(result.text);
		}
	}
	return xml;
}
