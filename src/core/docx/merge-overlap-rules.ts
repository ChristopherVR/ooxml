// What a choice between two versions of a Word file can be made for, how each place is called, and
// what must still be there once the choices are made.
import type { MergeRun } from '../opc/merge-graph';
import { allElements } from '../opc/merge-refs';
import type { MergeOverlapStep } from '../text/merge-overlap';
import type { OverlapRules } from '../xml/merge-overlap-content';
import { NS } from '../xml/namespaces';
import { buildXml, elements } from '../xml/xml';
import { word as isWord } from './merge-options';

const wordAttribute = (node: Element, name: string) =>
	node.getAttributeNS(node.namespaceURI, name) ?? undefined;
const all = (root: Element, name: string) =>
	Array.from(root.getElementsByTagNameNS(root.namespaceURI, name));

const OBJECTS = new Set(['drawing', 'pict', 'object']);
const NOTES = ['footnote', 'endnote', 'comment'] as const;
const ENTRIES = new Set(['num', 'abstractNum', 'docDefaults', 'latentStyles']);
const UNITS = new Set([
	...['p', 'style', 'sectPr', 'tblPr', 'trPr', 'tcPr', 'tbl'],
	...['headerReference', 'footerReference'],
	...NOTES,
	...OBJECTS,
	...ENTRIES,
]);
const EXTENDED = new Set(['commentEx', 'commentId', 'commentExtensible', 'person']);
const LISTS = new Set([
	...['body', 'tbl', 'tc', 'hdr', 'ftr', 'txbxContent', 'sdtContent'],
	...NOTES,
	...NOTES.map((name) => `${name}s`),
	...['styles', 'numbering'],
]);
const FIXED = new Set(['sectPr', 'tblPr', 'tblGrid', 'tcPr', 'docDefaults', 'latentStyles']);
const TEXT: Readonly<Record<string, string>> = {
	tab: '\t',
	br: '\n',
	cr: '\n',
	noBreakHyphen: '\u2011',
};

const above = (node: Element, name: string): Element | undefined => {
	for (let up = node.parentNode; up?.nodeType === 1; up = up.parentNode)
		if ((up as Element).localName === name && isWord(up as Element)) return up as Element;
	return undefined;
};
const numberIn = (parent: Element, node: Element) =>
	elements(parent)
		.filter((child) => child.localName === node.localName)
		.indexOf(node) + 1;

/** The header or footer that a part is. */
function side(path: string): MergeOverlapStep[] {
	const found = /(header|footer)(\d*)\.xml$/u.exec(path);
	return found ? [{ kind: found[1] as 'header' | 'footer', number: Number(found[2] || 1) }] : [];
}
/** The header, footer, note or comment a place is in, and the list its paragraphs are counted in. */
function area(node: Element, root: Element, path: string) {
	const steps = side(path);
	for (const kind of NOTES) {
		const note = node.localName === kind ? node : above(node, kind);
		const id = note && wordAttribute(note, 'id');
		if (note && id !== undefined) return { steps: [{ kind, name: id }], within: note };
	}
	return { steps, within: root };
}

/** What a drawing, or another element with one in it, shows. */
export function objectStep(element: Element, name?: string): MergeOverlapStep {
	const nodes = allElements(element);
	const has = (namespace: string, localName: string) =>
		nodes.some((node) => node.namespaceURI === namespace && node.localName === localName);
	const kind =
		has(NS.c, 'chart') || has(NS.cx, 'chart')
			? 'chart'
			: has(NS.dgm, 'relIds')
				? 'smartArt'
				: nodes.some(({ localName }) => localName === 'OLEObject' || localName === 'oleObj')
					? 'object'
					: nodes.some(({ localName }) => localName === 'blip' || localName === 'imagedata')
						? 'picture'
						: 'object';
	const own =
		name ?? nodes.find(({ localName }) => localName === 'docPr')?.getAttribute('name') ?? undefined;
	return own ? { kind, name: own } : { kind };
}

export function wordOverlapRules(path: string, run: MergeRun, logical: string): OverlapRules {
	const count = (within: Element, name: string, node: Element) =>
		all(within, name).indexOf(node) + 1;
	const place = (element: Element): MergeOverlapStep[] => {
		const root = element.ownerDocument.documentElement;
		const { steps, within } = area(element, root, path);
		const name = element.localName;
		if (!isWord(element) || ENTRIES.has(name) || FIXED.has(element.parentNode?.nodeName ?? ''))
			return EXTENDED.has(name) ? [{ kind: 'comment' }] : [partStep(path)];
		if (name === 'p') return [...steps, { kind: 'paragraph', number: count(within, 'p', element) }];
		if (name === 'style') {
			const title = elements(element).find((child) => child.localName === 'name');
			const id = wordAttribute(element, 'styleId') ?? '';
			return [{ kind: 'style', name: (title && wordAttribute(title, 'val')) ?? id }];
		}
		if (name === 'sectPr') return [{ kind: 'section', number: count(within, 'sectPr', element) }];
		if (name === 'headerReference' || name === 'footerReference') {
			const section = above(element, 'sectPr');
			const type = wordAttribute(element, 'type');
			return [
				...(section ? place(section) : []),
				{ kind: name === 'headerReference' ? 'header' : 'footer', ...(type ? { name: type } : {}) },
			];
		}
		if (OBJECTS.has(name)) {
			const paragraph = above(element, 'p');
			return [...(paragraph ? place(paragraph) : steps), objectStep(element)];
		}
		const table = name === 'tbl' ? element : above(element, 'tbl');
		// A part of a paragraph, such as the content of an inline control.
		const paragraph = above(element, 'p');
		if (paragraph && above(paragraph, 'tbl') === table) return place(paragraph);
		if (!table) return steps.length ? steps : [partStep(path)];
		const at: MergeOverlapStep[] = [
			...steps,
			{ kind: 'table', number: count(within, 'tbl', table) },
		];
		if (name === 'tbl') return at;
		const row = name === 'tr' ? element : above(element, 'tr');
		const cell = above(element, 'tc');
		if (row) at.push({ kind: 'row', number: numberIn(table, row) });
		if (name === 'tr') return at;
		if (row && cell) at.push({ kind: 'column', number: numberIn(row, cell) });
		return [...at, { kind: 'format' }];
	};
	return {
		unit: (element) =>
			(isWord(element) ? UNITS : EXTENDED).has(element.localName) ||
			(!isWord(element) && element.parentNode === element.ownerDocument.documentElement),
		isList: (element) => isWord(element) && LISTS.has(element.localName),
		isFixed: (child) => isWord(child) && FIXED.has(child.localName),
		canSplit([base, ...others]) {
			if (base!.localName !== 'tbl') return true;
			// Rows of two versions fit into one table only while both have its columns.
			const grid = (table: Element) =>
				elements(table)
					.filter((child) => child.localName === 'tblGrid')
					.map(buildXml)
					.join('');
			return (
				others.every((table) => grid(table) === grid(base!)) &&
				[base!, ...others].every((table) => !all(table, 'vMerge').length)
			);
		},
		isParagraph: (element) => isWord(element) && element.localName === 'p',
		place,
		placeRun(items) {
			if (
				items.every(({ localName }) => localName === 'tr') ||
				(!items[1] && items[0]!.localName === 'tbl')
			)
				return undefined;
			const paragraphs = items.flatMap((item) =>
				isWord(item) && item.localName === 'p' ? [item] : all(item, 'p'),
			);
			// A mark between two paragraphs, for example.
			for (let next = items[0]!.nextSibling; !paragraphs.length && next; next = next.nextSibling)
				if (next.nodeType === 1 && (next as Element).localName === 'p')
					paragraphs.push(next as Element);
			if (!paragraphs.length) return items.some(isWord) ? undefined : [partStep(path)];
			const [first, last] = [place(paragraphs[0]!), place(paragraphs.at(-1)!)];
			const [from, to] = [first.at(-1)!, last.at(-1)!];
			return first.length === last.length && to.number! > from.number!
				? [...first.slice(0, -1), { ...from, to: to.number! }]
				: first;
		},
		whole: () => [side(path)[0] ?? partStep(path)],
		text(element) {
			if (!isWord(element)) return undefined;
			if (element.localName === 't') return element.textContent ?? '';
			return Object.hasOwn(TEXT, element.localName) && element.parentNode?.nodeName !== 'w:tabs'
				? TEXT[element.localName]
				: undefined;
		},
		isObject: (element) => isWord(element) && OBJECTS.has(element.localName),
		describe: (attribute) => run.describe(logical, attribute),
	};
}

/** What a part is that has no text of its own to name a place in. */
export function partStep(path: string): MergeOverlapStep {
	const name = path.slice(path.lastIndexOf('/') + 1).replace(/\d*\.\w+$/u, '');
	if (/^word\/document\d*\.xml$/u.test(path)) return { kind: 'document' };
	if (path.startsWith('word/glossary/')) return { kind: 'document', name: 'glossary' };
	if (name === 'styles') return { kind: 'style' };
	if (name === 'footnotes') return { kind: 'footnote' };
	if (name === 'endnotes') return { kind: 'endnote' };
	if (name.startsWith('comments')) return { kind: 'comment' };
	if (path.startsWith('customXml/')) return { kind: 'data', name: path.slice('customXml/'.length) };
	if (/\/media\//u.test(path))
		return { kind: 'picture', name: path.slice(path.lastIndexOf('/') + 1) };
	if (/\/embeddings\//u.test(path))
		return { kind: 'object', name: path.slice(path.lastIndexOf('/') + 1) };
	return name === 'settings' ? { kind: 'settings' } : { kind: 'settings', name };
}

/** A cell without a paragraph at its end, half of a field or of another range. */
export function wordFaults(root: Element): string[] {
	const faults: string[] = [];
	const ranges = new Map<string, number>();
	let fields = 0;
	for (const node of allElements(root)) {
		if (!isWord(node)) continue;
		if (node.localName === 'fldChar') {
			const type = wordAttribute(node, 'fldCharType');
			fields += type === 'begin' ? 1 : type === 'end' ? -1 : 0;
			if (fields < 0) faults.push('a field has no beginning');
		}
		const range = RANGE.exec(node.localName);
		const id = range && wordAttribute(node, 'id');
		if (id) {
			const key = `${range[1]} ${id}`;
			ranges.set(key, (ranges.get(key) ?? 0) + (range[2] === 'Start' ? 1 : -1));
		}
	}
	if (fields > 0) faults.push('a field has no end');
	for (const [key, open] of ranges) if (open) faults.push(`half of ${key} is missing`);
	return faults;
}
const RANGE = /^(moveFromRange|moveToRange|perm)(Start|End)$/u;
