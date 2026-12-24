// The notes, comments, lists and styles that the text of a Word file names by an id. Word numbers
// notes, comments and lists anew when it saves, so before a merge equal ones get one id in all
// versions and new ones an id of their own. What the merged text names is kept, whoever removed it,
// and a note or comment lives exactly as long as the text that refers to it.
import { digestText } from '../opc/merge-package';
import { VERSIONS, allElements, type PartGraph, type Version } from '../opc/merge-refs';
import type { MergeRun } from '../opc/merge-graph';
import { MERGED, STATE } from '../xml/merge-overlap-content';
import { buildXml, elements } from '../xml/xml';
import { word } from './merge-options';

const WORD_2010 = 'http://schemas.microsoft.com/office/word/2010/wordml';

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
	// Footnote/endnote separator entries (separator, continuationSeparator, continuationNotice)
	// are identified by their fixed type, never by a generated paragraph id, so two versions that
	// both create the first footnote share one separator instead of renumbering duplicates.
	const noteType = kind.isText ? get(entry, 'type') : undefined;
	if (noteType && noteType !== 'normal') return `type ${noteType}`;
	const paragraph = kind.isText && named(entry, ['p']).at(-1)?.getAttributeNS(WORD_2010, 'paraId');
	if (paragraph) return `paragraph ${paragraph}`;
	const copy = entry.cloneNode(true) as Element;
	copy.removeAttributeNS(entry.namespaceURI, kind.id);
	return buildXml(copy);
}

/** Canonical XML of a separator note ignoring generated w14:paraId/w14:textId attributes. */
function separatorFingerprint(entry: Element): string {
	const copy = entry.cloneNode(true) as Element;
	for (const p of named(copy, ['p'])) {
		p.removeAttributeNS(WORD_2010, 'paraId');
		p.removeAttributeNS(WORD_2010, 'textId');
	}
	return buildXml(copy);
}

/** The new ids of the entries of one version: those of the base, and unused ones for new entries. */
function newIds(
	kind: EntryKind,
	base: ReadonlyMap<string, string>,
	own: ReadonlyMap<string, string>,
	taken: Map<string, string>,
): Map<string, string> {
	const ids = new Map<string, string>();
	const left = new Set(base.keys());
	const pair = (id: string, to: string | undefined) => {
		if (to === undefined || !left.has(to)) return;
		ids.set(id, to);
		left.delete(to);
	};
	for (const [id, key] of own) if (base.get(id) === key) pair(id, id);
	const byKey = new Map<string, string[]>();
	for (const id of [...left].reverse()) {
		const list = byKey.get(base.get(id)!);
		if (list) list.push(id);
		else byKey.set(base.get(id)!, [id]);
	}
	for (const [id, key] of own) if (!ids.has(id)) pair(id, byKey.get(key)?.pop());
	// The same id with other content: edited, unless it says that it is something else.
	for (const [id, key] of own)
		if (!ids.has(id) && !(kind.isText && key.startsWith('paragraph '))) pair(id, id);
	let next = Math.max(0, ...[...taken.keys(), ...own.keys()].map(Number).filter(Number.isFinite));
	for (const [id, key] of own) {
		if (ids.has(id)) continue;
		const free = taken.has(id) && taken.get(id) !== key ? String(++next) : id;
		ids.set(id, free);
		taken.set(free, key);
	}
	return ids;
}

const docsOf = (graph: PartGraph, version: Version) =>
	graph
		.merged()
		.flatMap((logical) => (logical.startsWith('word/') ? [graph.path(version, logical)] : []))
		.filter((path) => path !== undefined);

/** Gives equal notes, comments and lists one id in all versions, and different ones never one. */
export function settleEntryIds(graph: PartGraph): void {
	for (const kind of [...NOTES, ABSTRACT, NUM]) {
		const lists = VERSIONS.map((version) => {
			const path = graph.path(version, pathOf(kind.part));
			const root = path && graph.versions[version].doc(path).documentElement;
			return new Map(
				(root ? entriesOf(root, kind) : []).map((entry) => [
					get(entry, kind.id) ?? '',
					identity(entry, kind),
				]),
			);
		});
		const taken = new Map(lists[0]);
		const firstSeparators = new Map<string, Element>();
		for (const version of [1, 2] as const) {
			const ids = newIds(kind, lists[0]!, lists[version]!, taken);
			const partPath = graph.path(version, pathOf(kind.part));
			if (kind.isText && partPath) {
				const root = graph.versions[version].doc(partPath).documentElement;
				for (const entry of entriesOf(root, kind)) {
					const noteType = get(entry, 'type');
					if (!noteType || noteType === 'normal') continue;
					const id = get(entry, kind.id) ?? '';
					if (lists[0]!.has(id)) continue;
					const prior = firstSeparators.get(noteType);
					if (!prior) {
						firstSeparators.set(noteType, entry);
					} else if (separatorFingerprint(prior) === separatorFingerprint(entry)) {
						// Both versions generated the same default separator with different paraIds;
						// align the paraId so the XML merge sees one identical separator addition.
						const priorPs = named(prior, ['p']);
						const ownPs = named(entry, ['p']);
						if (priorPs.length === ownPs.length) {
							for (let i = 0; i < ownPs.length; i += 1) {
								for (const attr of ['paraId', 'textId']) {
									const val = priorPs[i]!.getAttributeNS(WORD_2010, attr);
									if (val !== null) ownPs[i]!.setAttributeNS(WORD_2010, `w14:${attr}`, val);
									else ownPs[i]!.removeAttributeNS(WORD_2010, attr);
								}
							}
							graph.versions[version].changed.add(partPath);
						}
					}
				}
			}
			if ([...ids].every(([from, to]) => from === to)) continue;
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
}

/** Lets a reference to a note or comment change with its text, so that removing one is noticed. */
export function markEntries(graph: PartGraph): void {
	for (const version of VERSIONS)
		for (const kind of NOTES) {
			const path = graph.path(version, pathOf(kind.part));
			if (!path) continue;
			const states = new Map(
				entriesOf(graph.versions[version].doc(path).documentElement, kind).map((entry) => [
					get(entry, kind.id),
					`${MERGED}${digestText(buildXml(entry))}`,
				]),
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
		keepNeeded(text, needed, roots);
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
