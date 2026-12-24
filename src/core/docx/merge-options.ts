// How the XML of a Word part is merged: what has an identity, which lists and property groups there
// are, and in which order the schema wants them.
import { MERGED, STATE, mergeState } from '../xml/merge-overlap-content';
import { guardItems } from '../xml/merge-items';
import type { XmlMergeOptions } from '../xml/merge-three-way';
import { NS } from '../xml/namespaces';
import { normalizeNamespaceUri } from '../xml/strict-namespace-map';
import { RPR_ORDER, SECTPR_ORDER } from './element-order';
import { PPR_ORDER } from './tab-stops';
import { CELL_BORDER_ORDER, CELL_ORDER, ROW_ORDER, TABLE_ORDER } from './write-table-properties';

export const WORD_2010 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const POSITIONAL = new Set([
	'body',
	'p',
	'r',
	'hyperlink',
	'sdtContent',
	'tbl',
	'tr',
	'tc',
	'hdr',
	'ftr',
	'footnote',
	'endnote',
	'comment',
	'txbxContent',
]);
const propertyOrders = new Map<string, readonly (string | readonly string[])[]>([
	['rPr', RPR_ORDER],
	['pPr', PPR_ORDER],
	['sectPr', SECTPR_ORDER],
	['tblPr', TABLE_ORDER],
	['trPr', ROW_ORDER],
	['tcPr', CELL_ORDER],
	['tcBorders', CELL_BORDER_ORDER],
]);
export const word = (node: Element) => normalizeNamespaceUri(node.namespaceURI ?? '') === NS.w;

function childOrder(element: Element, parent: Element): number | undefined {
	if (!word(element) || !word(parent)) return;
	const index = propertyOrders.get(parent.localName)?.indexOf(element.localName);
	return index !== undefined && index >= 0 ? index : undefined;
}
const IDS: Readonly<Record<string, string>> = {
	comment: 'id',
	footnote: 'id',
	endnote: 'id',
	style: 'styleId',
	num: 'numId',
	abstractNum: 'abstractNumId',
	lvl: 'ilvl',
	lvlOverride: 'ilvl',
	headerReference: 'type',
	footerReference: 'type',
};
/** What the parts beside the comments know a comment or a person by. */
const EXTENDED_IDS: Readonly<Record<string, string>> = {
	commentEx: 'paraId',
	commentId: 'paraId',
	commentExtensible: 'durableId',
	person: 'author',
};

function keyElement(element: Element): string | undefined {
	const extended = Object.hasOwn(EXTENDED_IDS, element.localName)
		? EXTENDED_IDS[element.localName]
		: undefined;
	if (extended && !word(element)) {
		const id = element.getAttributeNS(element.namespaceURI, extended);
		return id ? `${element.localName}:${id}` : undefined;
	}
	if (!word(element)) return undefined;
	if (element.localName === 'p') {
		const id = element.getAttributeNS(WORD_2010, 'paraId');
		return id ? `paragraph:${id}` : undefined;
	}
	const attribute = Object.hasOwn(IDS, element.localName) ? IDS[element.localName] : undefined;
	if (!attribute) return undefined;
	const id = element.getAttributeNS(element.namespaceURI, attribute);
	return id ? `${element.localName}:${id}` : undefined;
}

const CHANGE = /^(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|\w+Change)$/u;
const RANGE = /^(bookmark|moveFromRange|moveToRange|perm)(?:Start|End)$/u;
const attributeOf = (element: Element, name: string) =>
	element.getAttributeNodeNS(element.namespaceURI, name);

/** A paragraph's id, and the id and name of a range or a comment's place: one of each in a part. */
function uniqueNames(element: Element): string[] {
	if (!word(element)) return [];
	const names: string[] = [];
	const paragraph = element.getAttributeNS(WORD_2010, 'paraId');
	if (paragraph) names.push(`paragraph ${paragraph}`);
	if (/(?:Start|commentReference)$/u.test(element.localName))
		for (const name of ['id', 'name']) {
			const value = attributeOf(element, name)?.value.toLowerCase();
			if (value) names.push(`${element.localName} ${name} ${value}`);
		}
	return names;
}

/**
 * Gives tracked changes and ranges both versions numbered alike ids of their own. Nothing refers to
 * the id of a change, and only its end to that of a range; one whose end is not certain keeps it,
 * as a comment does, and the merge asks. Word's own bookmark for the last edit is kept once.
 */
function separateIds(root: Element): void {
	const used = new Set<string>();
	const changes = new Set<string>();
	const ranges = new Map<string, Element[]>();
	const marked = Array.from(root.getElementsByTagName('*')).filter(
		(element) => word(element) && attributeOf(element, 'id'),
	);
	for (const element of marked) used.add(attributeOf(element, 'id')!.value);
	let next = 0;
	const free = () => {
		while (used.has(String(next))) next++;
		used.add(String(next));
		return String(next);
	};
	for (const element of marked) {
		const id = attributeOf(element, 'id')!;
		if (CHANGE.test(element.localName)) {
			if (changes.has(id.value)) id.value = free();
			changes.add(id.value);
		}
		const kind = RANGE.exec(element.localName)?.[1];
		if (kind)
			ranges.set(`${kind} ${id.value}`, [...(ranges.get(`${kind} ${id.value}`) ?? []), element]);
	}
	let edits = 0;
	for (const marks of ranges.values()) {
		if (
			marks.length % 2 ||
			marks.some((mark, i) => mark.localName.endsWith('End') !== (i % 2 === 1))
		)
			continue;
		for (let i = 0; i < marks.length; i += 2) {
			const pair = marks.slice(i, i + 2);
			if (attributeOf(pair[0]!, 'name')?.value.toLowerCase() === '_goback' && edits++)
				for (const mark of pair) mark.parentNode?.removeChild(mark);
			else if (i) {
				const id = free();
				for (const mark of pair) attributeOf(mark, 'id')!.value = id;
			}
		}
	}
}

/** Attributes that say which editing session wrote something; the version stored last wins. */
export const SESSION = /^(?:rsid\w*|textId)$/u;

/** The state of a reference to a note or comment: which one it is, and a digest of its text. */
export const entryState = (id: string, digest: string): string =>
	`${MERGED}${encodeURIComponent(id)}.${digest}`;
/** A note that both versions changed is merged by itself, unless one put another in its place. */
function stateOf(values: readonly (string | undefined)[]): string | undefined {
	const [local, remote] = values.map((value) => value && /^m:([^.]*)\./u.exec(value)?.[1]);
	return local === remote ? mergeState(STATE, values) : undefined;
}

export const wordMergeOptions: XmlMergeOptions = {
	keyElement,
	uniqueNames,
	settle: separateIds,
	childOrder,
	guardItems,
	propertyGroup: (element) =>
		word(element) && element.localName !== 'sectPr' && propertyOrders.has(element.localName),
	allowPositional: (parent) => word(parent) && POSITIONAL.has(parent.localName),
	allowResize: (_parent, child) =>
		word(child) && (child.localName === 'p' || child.localName === 'r'),
	allowText: (element) =>
		(word(element) || normalizeNamespaceUri(element.namespaceURI ?? '') === NS.a) &&
		element.localName === 't',
	resolveAttribute: (name, [, local, remote]) =>
		SESSION.test(name) ? (remote ?? local) : name === STATE ? stateOf([local, remote]) : undefined,
};
