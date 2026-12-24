// The notes of a Word file that hold no text of the author: the lines above the footnotes and
// endnotes. A file has one of each kind, which the settings name by its id. Word writes them with the
// first note, and gives their paragraphs other ids whenever it saves, so neither says that they are
// two. The same holds for the styles that Word adds with a note or a list.
import { VERSIONS, allElements, type PartGraph, type Version } from '../opc/merge-refs';
import { writeRoot } from '../opc/merge-write';
import { buildXml, elements } from '../xml/xml';
import { SESSION, WORD_2010, word } from './merge-options';
import { insertSetting } from './settings';

const SETTINGS = 'word/settings.xml';
const NOTES = ['footnote', 'endnote'] as const;
const get = (node: Element, name: string) =>
	node.getAttributeNS(node.namespaceURI, name) ?? undefined;
const rootOf = (graph: PartGraph, version: Version, logical: string) => {
	const path = graph.path(version, logical);
	return path && graph.versions[version].has(path)
		? graph.versions[version].doc(path).documentElement
		: undefined;
};
const entriesOf = (root: Element | undefined, name: string) =>
	(root ? elements(root) : []).filter((node) => word(node) && node.localName === name);

/** What a separator is; undefined for a note with text. */
export function separatorType(note: Element): string | undefined {
	const type = note.localName === 'comment' ? undefined : get(note, 'type');
	return type === 'normal' ? undefined : type;
}
/** The ids of the separators of a part. */
export const separatorIds = (root: Element, name: string): string[] =>
	entriesOf(root, name).flatMap((note) => (separatorType(note) ? [get(note, 'id') ?? ''] : []));

/** The markup of an entry without what says which editing session wrote it. */
function contentOf(entry: Element): string {
	const copy = entry.cloneNode(true) as Element;
	for (const node of allElements(copy)) {
		if (node !== copy && word(node) && node.localName === 'rsid') {
			node.parentNode?.removeChild(node);
			continue;
		}
		for (const attribute of Array.from(node.attributes))
			if (SESSION.test(attribute.localName) || attribute.localName === 'paraId')
				node.removeAttributeNode(attribute);
	}
	return buildXml(copy);
}
const PLAIN = new Set(['p', 'pPr', 'spacing', 'r', 'separator', 'continuationSeparator']);
/** The spacing that programs give a separator. */
const SPACING: Readonly<Record<string, string>> = { after: '0', line: '240', lineRule: 'auto' };
const LINES = new Set(['separator', 'continuationSeparator']);
/** Whether a separator is as a program writes it, not as someone has changed it. */
function isPlain(note: Element): boolean {
	const nodes = elements(note).flatMap((child) => allElements(child));
	const names = (list: ReadonlySet<string>) =>
		nodes.map((node) => node.localName).filter((name) => list.has(name));
	const type = separatorType(note) ?? '';
	return (
		names(new Set(['p'])).length === 1 &&
		names(LINES).join() === (LINES.has(type) ? type : '') &&
		nodes.every(
			(node) =>
				word(node) &&
				PLAIN.has(node.localName) &&
				Array.from(node.attributes).every(
					({ localName, name, value }) =>
						name.startsWith('xmlns') ||
						SESSION.test(localName) ||
						localName === 'paraId' ||
						(node.localName === 'spacing' && SPACING[localName] === value),
				),
		)
	);
}

/** Gives entries that differ only in who saved them, or in which program wrote them, one content. */
function align(
	graph: PartGraph,
	part: string,
	name: string,
	idOf: (entry: Element) => string | undefined,
	isOurs?: (entry: Element) => boolean,
): void {
	const lists = VERSIONS.map(
		(version) =>
			new Map(
				entriesOf(rootOf(graph, version, part), name).flatMap((entry) => {
					const id = idOf(entry);
					return id === undefined ? [] : [[id, entry] as const];
				}),
			),
	);
	const [base, mine, theirs] = lists as [Map<string, Element>, ...Map<string, Element>[]];
	const put = (version: 1 | 2, id: string, entry: Element) => {
		const own = lists[version]!.get(id)!;
		const next = own.ownerDocument.importNode(entry, true);
		own.parentNode!.replaceChild(next, own);
		lists[version]!.set(id, next);
		graph.versions[version].changed.add(graph.path(version, part)!);
	};
	const isAlike = (a: Element, b: Element) => {
		if (buildXml(a) === buildXml(b)) return 'same';
		return contentOf(a) === contentOf(b) ? 'alike' : undefined;
	};
	// Word gives the paragraph of a separator another id whenever it saves: it is still that one.
	const paragraphs = (entry: Element) =>
		elements(entry).filter((node) => word(node) && node.localName === 'p');
	const alignParagraph = (version: 1 | 2, entry: Element, other: Element) => {
		const [[own, ...more], [first, ...others]] = [paragraphs(entry), paragraphs(other)];
		if (!own || !first || more.length || others.length) return;
		const id = first.getAttributeNodeNS(WORD_2010, 'paraId');
		if (own.getAttributeNS(WORD_2010, 'paraId') === (id?.value ?? '')) return;
		if (id) own.setAttributeNS(WORD_2010, id.name, id.value);
		else own.removeAttributeNS(WORD_2010, 'paraId');
		graph.versions[version].changed.add(graph.path(version, part)!);
	};
	if (isOurs)
		for (const version of [1, 2] as const)
			for (const [id, entry] of lists[version]!) {
				const other = base.get(id) ?? (version === 2 ? mine!.get(id) : undefined);
				if (other) alignParagraph(version, entry, other);
			}
	for (const version of [1, 2] as const)
		for (const [id, entry] of lists[version]!) {
			const old = base.get(id);
			if (old && isAlike(old, entry) === 'alike') put(version, id, old);
		}
	for (const id of theirs!.keys()) {
		const [own, other] = [mine!.get(id), theirs!.get(id)!];
		if (!own) continue;
		const like = isAlike(own, other);
		if (like === 'alike') put(2, id, own);
		else if (like || base.has(id) || !isOurs) continue;
		else if (isOurs(own)) put(1, id, other);
		else if (isOurs(other)) put(2, id, own);
	}
}

/** Makes one entry of each separator and style that the versions have alike. */
export function alignEntries(graph: PartGraph): void {
	for (const note of NOTES)
		align(
			graph,
			`word/${note}s.xml`,
			note,
			(entry) => (separatorType(entry) ? get(entry, 'id') : undefined),
			isPlain,
		);
	align(graph, 'word/styles.xml', 'style', (entry) => get(entry, 'styleId'));
}

/**
 * Lets the settings of each version name the separators by their new `ids`, and all of them, since
 * the merge takes the settings of one version and the separators of both.
 */
export function settleSettings(
	graph: PartGraph,
	ids: (version: Version, note: string) => ReadonlyMap<string, string> | undefined,
): void {
	const roots = VERSIONS.map((version): Element | undefined =>
		graph.versions[version].has(SETTINGS)
			? graph.versions[version].doc(SETTINGS).documentElement
			: undefined,
	);
	const changed = new Set<Version>();
	for (const note of NOTES) {
		const boxes = roots.map((root) => entriesOf(root, `${note}Pr`)[0]);
		const named = boxes.map((box, version) => {
			const own = ids(version as Version, note);
			return entriesOf(box, note).map((entry) => {
				const attribute = entry.getAttributeNodeNS(entry.namespaceURI, 'id');
				const id = attribute ? own?.get(attribute.value) : undefined;
				if (attribute && id !== undefined && id !== attribute.value) {
					attribute.value = id;
					changed.add(version as Version);
				}
				return attribute?.value;
			});
		});
		const there = new Set(
			VERSIONS.flatMap((version) => {
				const root = rootOf(graph, version, `word/${note}s.xml`);
				return root ? separatorIds(root, note) : [];
			}),
		);
		const all = [...new Set(named.flat())].filter((id) => id !== undefined && there.has(id));
		for (const version of VERSIONS) {
			const root = roots[version];
			const missing = all.filter((id) => !named[version]!.includes(id));
			if (!root || !missing.length) continue;
			const prefix = root.tagName.slice(0, root.tagName.lastIndexOf(':') + 1);
			const create = (name: string) =>
				root.ownerDocument.createElementNS(root.namespaceURI, `${prefix}${name}`);
			let box = boxes[version];
			if (!box) insertSetting(root, (box = create(`${note}Pr`)));
			for (const id of missing) {
				const entry = box.appendChild(create(note));
				entry.setAttributeNS(root.namespaceURI, `${prefix || 'w:'}id`, id!);
			}
			changed.add(version);
		}
	}
	for (const version of changed)
		graph.versions[version].replace(SETTINGS, writeRoot(roots[version]!));
}
