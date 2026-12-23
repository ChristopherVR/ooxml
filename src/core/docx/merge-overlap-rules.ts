// What a choice between two versions of a Word file can be made for, how each place is called, and
// what must still be there once the choices are made.
import type { PartFaults, PartReader } from '../opc/merge-references';
import type { MergeOverlapStep } from '../text/merge-overlap';
import type { OverlapRules } from '../xml/merge-overlaps';
import { NS } from '../xml/namespaces';
import { normalizeNamespaceUri } from '../xml/strict-namespace-map';
import { elements } from '../xml/xml';

const isWord = (node: Element) => normalizeNamespaceUri(node.namespaceURI ?? '') === NS.w;
const wordAttribute = (node: Element, name: string) =>
	node.getAttributeNS(node.namespaceURI, name) ?? undefined;
const all = (root: Element, name: string) =>
	Array.from(root.getElementsByTagNameNS(root.namespaceURI, name));

const WHOLE = new Set(['p', 'style', 'sectPr', 'tblPr', 'trPr', 'tcPr']);
const PRESENCE = new Set(['tbl', 'footnote', 'endnote', 'comment']);
const TEXT: Readonly<Record<string, string>> = {
	tab: '\t',
	br: '\n',
	cr: '\n',
	noBreakHyphen: '\u2011',
};
const OBJECTS = new Set(['drawing', 'pict', 'object']);

const above = (node: Element, name: string): Element | undefined => {
	for (let up = node.parentNode; up?.nodeType === 1; up = up.parentNode)
		if ((up as Element).localName === name && isWord(up as Element)) return up as Element;
	return undefined;
};
const numberIn = (parent: Element, node: Element) =>
	elements(parent)
		.filter((child) => child.localName === node.localName)
		.indexOf(node) + 1;

/** The header, footer, note or comment a place is in, and the list its paragraphs are counted in. */
function area(node: Element, root: Element, path: string) {
	const steps: MergeOverlapStep[] = [];
	const side = /(header|footer)(\d*)\.xml$/u.exec(path);
	if (side) steps.push({ kind: side[1] as 'header' | 'footer', number: Number(side[2] || 1) });
	for (const kind of ['footnote', 'endnote', 'comment'] as const) {
		const note = node.localName === kind ? node : above(node, kind);
		const id = note && wordAttribute(note, 'id');
		if (note && id !== undefined) return { steps: [{ kind, name: id }], within: note };
	}
	return { steps, within: root };
}

export function wordOverlapRules(path: string): OverlapRules {
	return {
		unit(element) {
			if (!isWord(element)) return undefined;
			if (WHOLE.has(element.localName)) return 'whole';
			return PRESENCE.has(element.localName) ? 'presence' : undefined;
		},
		place(element) {
			const root = element.ownerDocument.documentElement;
			const { steps, within } = area(element, root, path);
			const count = (name: string, node: Element) => all(within, name).indexOf(node) + 1;
			const name = element.localName;
			if (name === 'p') return [...steps, { kind: 'paragraph', number: count('p', element) }];
			if (name === 'style') {
				const title = elements(element).find((child) => child.localName === 'name');
				const id = wordAttribute(element, 'styleId') ?? '';
				return [{ kind: 'style', name: (title && wordAttribute(title, 'val')) ?? id }];
			}
			if (name === 'sectPr') return [{ kind: 'section', number: count('sectPr', element) }];
			const table = name === 'tbl' ? element : above(element, 'tbl');
			if (!table) return steps;
			const at: MergeOverlapStep[] = [...steps, { kind: 'table', number: count('tbl', table) }];
			if (name === 'tbl') return at;
			const row = above(element, 'tr');
			const cell = above(element, 'tc');
			if (row) at.push({ kind: 'row', number: numberIn(table, row) });
			if (row && cell) at.push({ kind: 'column', number: numberIn(row, cell) });
			return [...at, { kind: 'format' }];
		},
		text(element) {
			if (!isWord(element)) return undefined;
			if (element.localName === 't') return element.textContent ?? '';
			return Object.hasOwn(TEXT, element.localName) && element.parentNode?.nodeName !== 'w:tabs'
				? TEXT[element.localName]
				: undefined;
		},
		isObject: (element) => isWord(element) && OBJECTS.has(element.localName),
	};
}

/** What names an entry of another part: the element that names it, that part, and the entry. */
const REFERENCES: Readonly<Record<string, readonly [part: string, entry: string, id: string]>> = {
	footnoteReference: ['footnotes', 'footnote', 'id'],
	endnoteReference: ['endnotes', 'endnote', 'id'],
	commentReference: ['comments', 'comment', 'id'],
	commentRangeStart: ['comments', 'comment', 'id'],
	pStyle: ['styles', 'style', 'styleId'],
	rStyle: ['styles', 'style', 'styleId'],
	tblStyle: ['styles', 'style', 'styleId'],
	basedOn: ['styles', 'style', 'styleId'],
	numId: ['numbering', 'num', 'numId'],
};
/** What cannot be without a paragraph, a table or another block. */
const CONTAINERS = ['tc', 'hdr', 'ftr', 'footnote', 'endnote', 'comment', 'txbxContent'];
const RANGE = /^(bookmark|commentRange|moveFromRange|moveToRange|perm)(Start|End)$/u;

async function entriesOf(read: PartReader, part: string, entry: string, id: string) {
	const root = await read(`word/${part}.xml`);
	return new Set(root ? all(root, entry).map((node) => wordAttribute(node, id)) : []);
}

/** Text that names something that is gone, a cell without a paragraph, half of a field or range. */
export const wordPartFaults: PartFaults = async (root, _path, read) => {
	const faults: string[] = [];
	const known = new Map<string, ReadonlySet<string | undefined>>();
	const ranges = new Map<string, number>();
	let fields = 0;
	for (const node of [root, ...Array.from(root.getElementsByTagName('*'))]) {
		if (!isWord(node)) continue;
		const name = node.localName;
		const reference = Object.hasOwn(REFERENCES, name) ? REFERENCES[name] : undefined;
		if (reference) {
			const [part, entry, id] = reference;
			if (!known.has(part)) known.set(part, await entriesOf(read, part, entry, id));
			const value = wordAttribute(node, part === 'styles' || part === 'numbering' ? 'val' : 'id');
			if (value && !(name === 'numId' && value === '0') && !known.get(part)!.has(value))
				faults.push(`${entry} ${value} is missing`);
		}
		if (CONTAINERS.includes(name)) {
			const blocks = elements(node).filter(
				(child) => !['tcPr', 'bookmarkStart', 'bookmarkEnd'].includes(child.localName),
			);
			if (!blocks.length || (name === 'tc' && blocks.at(-1)!.localName !== 'p'))
				faults.push(`a ${name} has no paragraph at its end`);
		}
		if (name === 'fldChar') {
			const type = wordAttribute(node, 'fldCharType');
			fields += type === 'begin' ? 1 : type === 'end' ? -1 : 0;
			if (fields < 0) faults.push('a field has no beginning');
		}
		const range = RANGE.exec(name);
		const id = range && wordAttribute(node, 'id');
		if (id) {
			const key = `${range[1]} ${id}`;
			ranges.set(key, (ranges.get(key) ?? 0) + (range[2] === 'Start' ? 1 : -1));
		}
	}
	if (fields > 0) faults.push('a field has no end');
	for (const [key, open] of ranges) if (open) faults.push(`half of ${key} is missing`);
	return faults;
};
