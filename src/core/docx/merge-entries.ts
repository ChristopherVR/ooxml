// The notes, comments, lists and styles that the text of a Word file names by an id. Word numbers
// notes, comments and lists anew when it saves, so before a merge equal ones get one id in all
// versions and new ones an id of their own. What the merged text names is kept, whoever removed it,
// and a note or comment lives exactly as long as the text that refers to it.
import { digestText } from '../opc/merge-package';
import { VERSIONS, allElements, type PartGraph, type Version } from '../opc/merge-refs';
import type { MergeRun } from '../opc/merge-graph';
import { STATE } from '../xml/merge-overlap-content';
import { buildXml, elements } from '../xml/xml';
import { WORD_2010, entryState, word } from './merge-options';
import { type EntryList, SEPARATOR, newIds } from './merge-entry-ids';
import type { TextRefs } from './merge-pairs';
import { alignEntries, separatorIds, separatorType, settleSettings } from './merge-separators';

interface EntryKind {
	part: string;
	entry: string;
	id: string;
	/** The elements that refer to one, and the attribute with which they do. */
	refs: readonly string[];
	refId: string;
	/** Whether an entry goes when no text refers to it any more. */
	isText?: boolean;
}
const NOTES: readonly EntryKind[] = [
	{
		part: 'footnotes',
		entry: 'footnote',
		id: 'id',
		refs: ['footnoteReference'],
		refId: 'id',
		isText: true,
	},
	{
		part: 'endnotes',
		entry: 'endnote',
		id: 'id',
		refs: ['endnoteReference'],
		refId: 'id',
		isText: true,
	},
	{
		part: 'comments',
		entry: 'comment',
		id: 'id',
		refs: ['commentReference', 'commentRangeStart', 'commentRangeEnd'],
		refId: 'id',
		isText: true,
	},
];
const ABSTRACT: EntryKind = {
	part: 'numbering',
	entry: 'abstractNum',
	id: 'abstractNumId',
	refs: ['abstractNumId'],
	refId: 'val',
};
const NUM: EntryKind = {
	part: 'numbering',
	entry: 'num',
	id: 'numId',
	refs: ['numId'],
	refId: 'val',
};
const STYLE: EntryKind = {
	part: 'styles',
	entry: 'style',
	id: 'styleId',
	refs: ['pStyle', 'rStyle', 'tblStyle', 'basedOn', 'link', 'next'],
	refId: 'val',
};
const pathOf = (part: string) => `word/${part}.xml`;
/** The parts whose text can refer to an entry. */
const STORY = /^word\/(?:document\d*|header\d*|footer\d*|footnotes|endnotes|comments)\.xml/u;
export const ENTRY_PARTS: ReadonlySet<string> = new Set(
	['footnotes', 'endnotes', 'comments'].map(pathOf),
);

const get = (node: Element, name: string) =>
	node.getAttributeNS(node.namespaceURI, name) ?? undefined;
const named = (root: Element, names: readonly string[]) =>
	allElements(root).filter((node) => word(node) && names.includes(node.localName));
const entriesOf = (root: Element, kind: EntryKind) =>
	elements(root).filter((node) => word(node) && node.localName === kind.entry);

/** What tells that two entries are one although their ids differ. */
function identity(entry: Element, kind: EntryKind): string {
	const type = kind.isText && separatorType(entry);
	if (type) return `${SEPARATOR}${type}`;
	const paragraph = kind.isText && named(entry, ['p']).at(-1)?.getAttributeNS(WORD_2010, 'paraId');
	if (paragraph) return `paragraph ${paragraph}`;
	const copy = entry.cloneNode(true) as Element;
	copy.removeAttributeNS(entry.namespaceURI, kind.id);
	return buildXml(copy);
}

const docsOf = (graph: PartGraph, version: Version) =>
	graph
		.merged()
		.flatMap((logical) => (logical.startsWith('word/') ? [graph.path(version, logical)] : []))
		.filter((path) => path !== undefined);

/** The entries that the text of a version refers to, each with the paragraph that first does. */
function textRefs(graph: PartGraph, version: Version, kind: EntryKind): Omit<EntryList, 'entries'> {
	const order = new Map<string, string>();
	const unique = new Set<string>();
	const spots = new Map<string, string>();
	for (const logical of graph.merged()) {
		const path = STORY.test(logical) ? graph.path(version, logical) : undefined;
		if (path === undefined || !graph.versions[version].has(path)) continue;
		const root = graph.versions[version].doc(path).documentElement;
		const paragraphs = named(root, ['p']);
		const counts = new Map<string, number>();
		for (const { textContent: text } of paragraphs)
			counts.set(text ?? '', (counts.get(text ?? '') ?? 0) + 1);
		for (const paragraph of paragraphs) {
			const text = paragraph.textContent ?? '';
			const place = text.trim() && counts.get(text) === 1 ? `${logical} ${text}` : '';
			if (place) unique.add(place);
			let offset = 0;
			const refs: [id: string, at: number][] = [];
			for (const node of allElements(paragraph)) {
				if (node.localName === 't') offset += node.textContent?.length ?? 0;
				if (!word(node) || node.localName !== kind.refs[0]) continue;
				const id = get(node, kind.refId);
				if (id !== undefined) refs.push([id, offset]);
			}
			const places = refs.map(([, at]) => at).join();
			for (const [index, [id]] of refs.entries()) {
				if (order.has(id)) continue;
				order.set(id, place);
				if (place) spots.set(id, `\n${place}\n${places} ${index}`);
			}
		}
	}
	return { text: { order, paragraphs: unique }, spots };
}
/** The definitions of lists in the order in which the text uses them. */
function definitionRefs(graph: PartGraph, version: Version, lists: Element): TextRefs {
	const order = new Map<string, string>();
	const nums = new Map(entriesOf(lists, NUM).map((node) => [get(node, NUM.id), node]));
	const { text } = textRefs(graph, version, NUM);
	for (const [id, place] of text.order) {
		const used = nums.get(id) && named(nums.get(id)!, ABSTRACT.refs)[0];
		const definition = used && get(used, ABSTRACT.refId);
		if (definition !== undefined && !order.has(definition)) order.set(definition, place);
	}
	return { order, paragraphs: text.paragraphs };
}

/** Gives equal notes, comments and lists one id in all versions, and different ones never one. */
export function settleEntryIds(graph: PartGraph): void {
	const changes = new Map<string, ReadonlyMap<string, string>>();
	for (const kind of [...NOTES, ABSTRACT, NUM]) {
		const lists = VERSIONS.map((version) => {
			const path = graph.path(version, pathOf(kind.part));
			const root = path && graph.versions[version].doc(path).documentElement;
			const entries = new Map(
				(root ? entriesOf(root, kind) : []).map((entry) => [
					get(entry, kind.id) ?? '',
					identity(entry, kind),
				]),
			);
			return kind === ABSTRACT && root
				? { entries, text: definitionRefs(graph, version, root), spots: new Map() }
				: { entries, ...textRefs(graph, version, kind) };
		});
		const taken = new Map(lists[0]!.entries);
		for (const version of [1, 2] as const) {
			const ids = newIds(kind, lists[0]!, lists[version]!, taken);
			if ([...ids].every(([from, to]) => from === to)) continue;
			changes.set(`${kind.entry} ${version}`, ids);
			for (const path of docsOf(graph, version)) {
				const root = graph.versions[version].doc(path).documentElement;
				for (const node of allElements(root)) {
					if (!word(node)) continue;
					const name =
						node.localName === kind.entry
							? kind.id
							: kind.refs.includes(node.localName)
								? kind.refId
								: undefined;
					const attribute = name && node.getAttributeNodeNS(node.namespaceURI, name);
					const id = attribute ? ids.get(attribute.value) : undefined;
					if (!attribute || id === undefined || id === attribute.value) continue;
					attribute.value = id;
					graph.versions[version].changed.add(path);
				}
			}
		}
	}
	alignEntries(graph);
	settleSettings(graph, (version, note) => changes.get(`${note} ${version}`));
}

/** Lets a reference to a note or comment change with its text, so that removing one is noticed. */
export function markEntries(graph: PartGraph): void {
	for (const version of VERSIONS)
		for (const kind of NOTES) {
			const path = graph.path(version, pathOf(kind.part));
			if (!path) continue;
			const states = new Map(
				entriesOf(graph.versions[version].doc(path).documentElement, kind).map((entry) => {
					const id = get(entry, kind.id);
					return [id, entryState(id ?? '', digestText(buildXml(entry)))];
				}),
			);
			for (const story of docsOf(graph, version))
				for (const node of named(graph.versions[version].doc(story).documentElement, [
					kind.refs[0]!,
				])) {
					const state = states.get(get(node, kind.refId));
					if (state) node.setAttribute(STATE, state);
				}
		}
}

/** The ids that the merged text refers to, and those of both versions while it is not settled. */
function neededIds(kind: EntryKind, run: MergeRun): Set<string> {
	const roots = [...run.roots].flatMap(([logical, root]) =>
		STORY.test(logical) || (kind === NUM && logical === pathOf('styles')) ? [root] : [],
	);
	return idsIn(kind, run.hasOpenText ? [...roots, ...versionRoots(run.graph, [1, 2])] : roots);
}
const idsIn = (kind: EntryKind, roots: readonly Element[]) =>
	new Set(
		roots.flatMap((root) =>
			// The range of a comment is not what keeps it.
			named(root, kind.isText ? [kind.refs[0]!] : kind.refs).map(
				(node) => get(node, kind.refId) ?? '',
			),
		),
	);
const versionRoots = (graph: PartGraph, versions: readonly Version[]) =>
	versions.flatMap((version) =>
		docsOf(graph, version)
			.filter((path) => STORY.test(path))
			.map((path) => graph.versions[version].doc(path).documentElement),
	);

/** The entries of a list by id: the first one, where an id is there twice. */
function indexOf(root: Element, kind: Pick<EntryKind, 'entry' | 'id'>): Map<string, Element> {
	const index = new Map<string, Element>();
	for (const node of elements(root)) {
		const id = node.localName === kind.entry ? get(node, kind.id) : undefined;
		if (id !== undefined && !index.has(id)) index.set(id, node);
	}
	return index;
}

/** Puts an entry that a version lacks at the place it has in another one. */
function insert(root: Element, index: Map<string, Element>, entry: Element, idName: string): void {
	const idOf = (node: Node) =>
		(node as Element).localName === entry.localName ? get(node as Element, idName) : undefined;
	let after: Element | undefined;
	for (let node = entry.previousSibling; node && !after; node = node.previousSibling)
		after = index.get(idOf(node) ?? '');
	const before = after
		? after.nextSibling
		: (elements(root).find((child) => child.localName === entry.localName) ?? null);
	const copy = root.ownerDocument.importNode(entry, true);
	root.insertBefore(copy, before);
	index.set(idOf(entry)!, copy);
}

/** Gives every version the entries of `kind` that `needed` names, from the version that has them. */
function keepNeeded(
	kind: Pick<EntryKind, 'entry' | 'id'>,
	needed: Iterable<string>,
	roots: readonly (Element | undefined)[],
): void {
	const indexes = roots.map((root) => root && indexOf(root, kind));
	const wanted = new Set(needed);
	// In the order of the lists, so that the entry before one is there already.
	const ids = new Set(indexes.flatMap((index) => [...(index?.keys() ?? [])]));
	for (const id of ids) {
		if (!wanted.has(id)) continue;
		// What a version changed is seen as its change; what both lost comes from the base.
		const [base, ...others] = indexes.map((index) => index?.get(id));
		// Both added one: they may differ, so the base must not get either of them.
		if (!base && others.every((entry) => entry)) continue;
		const source = (base ?? others.find((entry) => entry))!;
		for (const [at, root] of roots.entries())
			if (root && !indexes[at]!.has(id)) insert(root, indexes[at]!, source, kind.id);
	}
}

/** `inputs` of the merge: the parts with entries, with those the merged text needs. */
export function settleEntries(
	logical: string,
	roots: readonly (Element | undefined)[],
	run: MergeRun,
): void {
	const { graph } = run;
	const text = NOTES.find((kind) => pathOf(kind.part) === logical);
	if (text) {
		const needed = neededIds(text, run);
		// The settings name the separators, whichever version has them.
		const separators = roots.flatMap((root) => (root ? separatorIds(root, text.entry) : []));
		keepNeeded(text, [...needed, ...separators], roots);
		const known = idsIn(text, versionRoots(graph, VERSIONS));
		for (const root of roots)
			for (const entry of root ? entriesOf(root, text) : []) {
				const id = get(entry, text.id)!;
				if (known.has(id) && !needed.has(id)) root!.removeChild(entry);
			}
	} else if (logical === pathOf('styles')) {
		const needed = neededIds(STYLE, run);
		// The styles that these are based on, and so on.
		const styles = roots.map((root) => root && indexOf(root, STYLE));
		for (const id of needed)
			for (const index of styles) {
				const entry = index?.get(id);
				if (entry) for (const other of idsIn(STYLE, [entry])) needed.add(other);
			}
		keepNeeded(STYLE, needed, roots);
	} else if (logical === pathOf('numbering')) {
		const needed = neededIds(NUM, run);
		keepNeeded(NUM, needed, roots);
		const lists = roots.flatMap((root) =>
			(root ? entriesOf(root, NUM) : []).filter((entry) => needed.has(get(entry, NUM.id)!)),
		);
		keepNeeded(ABSTRACT, idsIn(ABSTRACT, lists), roots);
	} else {
		// Whether a comment is resolved, and what it answers, is in parts of its own.
		const comments = run.roots.get(pathOf('comments'));
		const paragraphs = (comments ? named(comments, ['p']) : []).map(
			(node) => node.getAttributeNS(WORD_2010, 'paraId') ?? '',
		);
		for (const entry of ['commentEx', 'commentId'])
			keepNeeded({ entry, id: 'paraId' }, paragraphs, roots);
	}
}

/** Whether `inputs` has something to do for a part. */
export const hasEntries = (logical: string): boolean =>
	ENTRY_PARTS.has(logical) ||
	/^word\/(?:styles|numbering|commentsExtended|commentsIds)\.xml/u.test(logical);
