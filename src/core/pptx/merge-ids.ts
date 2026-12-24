// Which slides, layouts and masters of three versions of a presentation are the same ones, and ids of
// their own for those that two versions added. PowerPoint names the parts of slides by their place in
// the show whenever it saves, so only the ids in the presentation tell which slide a part is.
import { linkKind } from '../opc/merge-package';
import { VERSIONS, allElements, type PartGraph, type Version } from '../opc/merge-refs';
import { NS } from '../xml/namespaces';
import { normalizeNamespaceUri } from '../xml/strict-namespace-map';
import { elements } from '../xml/xml';

export const MAIN = 'ppt/presentation.xml';
const AUTHORS = 'ppt/commentAuthors.xml';
const IDENTIFIED =
	/^ppt\/(?:slides\/slide|slideLayouts\/slideLayout|slideMasters\/slideMaster|notesSlides\/notesSlide)\d*\.xml$/u;
const COMMENTS = /^ppt\/comments\/[^/]+\.xml$/u;
/** Whether the presentation tells which of these parts is which. */
export const isIdentified = (path: string): boolean => IDENTIFIED.test(path);
export const isMany = (path: string): boolean => IDENTIFIED.test(path) || COMMENTS.test(path);

/** The relationship id an element gives, apart from its own id. */
export const relationOf = (element: Element): string | undefined =>
	Array.from(element.attributes).find(
		(attribute) => normalizeNamespaceUri(attribute.namespaceURI ?? '') === NS.r,
	)?.value;

const LISTED = new Set(['sldId', 'sldMasterId', 'sldLayoutId']);

/** The slides, masters and layouts of a version, by their ids in the presentation. */
function listed(graph: PartGraph, version: Version): Map<string, string> {
	const pack = graph.versions[version];
	const found = new Map<string, string>();
	const visit = (owner: string) => {
		if (!pack.has(owner)) return;
		const links = new Map(pack.links(owner).map((link) => [link.id, link.path]));
		for (const element of allElements(pack.doc(owner).documentElement)) {
			const path = LISTED.has(element.localName) && links.get(relationOf(element) ?? '');
			if (!path) continue;
			found.set(`${element.localName} ${element.getAttribute('id') ?? path}`, path);
			if (element.localName === 'sldMasterId') visit(path);
		}
	};
	visit(MAIN);
	return found;
}
/** The notes and comments of a slide. */
const attached = (graph: PartGraph, version: Version, slide: string, kind: string) => {
	const own = graph.versions[version].links(slide).filter((link) => linkKind(link.type) === kind);
	return own.length === 1 ? own[0]!.path : undefined;
};

/** `pair` of the merge: the parts of a version by those of the base. */
export function pairParts(graph: PartGraph, version: 1 | 2): Map<string, string> {
	const [base, own] = [listed(graph, 0), listed(graph, version)];
	const pairs = new Map<string, string>();
	for (const [id, path] of own) {
		const old = base.get(id);
		if (old) pairs.set(path, old);
	}
	const slides = [...pairs].filter(([path]) => path.startsWith('ppt/slides/'));
	for (const [path, old] of slides)
		for (const kind of ['notesSlide', 'comments']) {
			const mine = attached(graph, version, path, kind);
			if (!mine) continue;
			const before = attached(graph, 0, old, kind);
			if (before) pairs.set(mine, before);
			else if (version === 2) {
				// Both gave this slide its first notes.
				const other = graph.path(1, old) && attached(graph, 1, graph.path(1, old)!, kind);
				if (other) pairs.set(mine, graph.logical(1, other));
			}
		}
	// A part that the presentation of neither version lists has only its name.
	const known = new Set([...base.values(), ...own.values(), ...pairs.keys(), ...pairs.values()]);
	for (const path of graph.versions[version].names)
		if (isIdentified(path) && graph.versions[0].has(path) && !known.has(path))
			pairs.set(path, path);
	return pairs;
}

const FIRST_SLIDE = 256;
const FIRST_MASTER = 2 ** 31;

/** Gives what both versions added under one id another id in the stored version. */
export function settleSlideIds(graph: PartGraph): void {
	const lists = VERSIONS.map((version) => listed(graph, version));
	for (const isSlide of [true, false]) {
		const names = isSlide ? ['sldId'] : ['sldMasterId', 'sldLayoutId'];
		/** What each id names, by the name of the part in the merge. */
		const entries = VERSIONS.map((version) =>
			[...lists[version]!].flatMap(([key, path]) => {
				const [name, id] = key.split(' ') as [string, string];
				return names.includes(name) ? [{ id, logical: graph.logical(version, path) }] : [];
			}),
		);
		const taken = new Map([...entries[0]!, ...entries[1]!].map(({ id, logical }) => [id, logical]));
		const first = isSlide ? FIRST_SLIDE : FIRST_MASTER;
		const used = new Set(entries.flat().map(({ id }) => id));
		let next = entries.flat().reduce((max, { id }) => Math.max(max, Number(id) || 0), first);
		const free = () => {
			// Slides have the lower half of the numbers and masters the upper one; a deck can use the last.
			if (next >= (isSlide ? FIRST_MASTER : 2 * FIRST_MASTER) - 1) next = first;
			do next++;
			while (used.has(String(next)));
			used.add(String(next));
			return String(next);
		};
		const ids = new Map<string, string>();
		for (const { id, logical } of entries[2]!)
			if (taken.has(id) && taken.get(id) !== logical) ids.set(id, free());
		if (!ids.size) continue;
		changeEach(graph, (element) => {
			// A section, a zoom and a comment say which slide they are for by its id too.
			const attributes = Array.from(element.attributes).filter(
				({ localName }) =>
					(localName === 'id' && names.includes(element.localName)) ||
					(isSlide && localName === 'sldId'),
			);
			return attributes.map((attribute) => [attribute, ids.get(attribute.value)] as const);
		});
	}
}

/** Changes attributes in all merged parts of the stored version. */
function changeEach(
	graph: PartGraph,
	of: (element: Element) => readonly (readonly [Attr, string | undefined])[],
): void {
	const pack = graph.versions[2];
	for (const logical of graph.merged()) {
		const path = graph.path(2, logical);
		if (!path?.startsWith('ppt/')) continue;
		for (const element of allElements(pack.doc(path).documentElement))
			for (const [attribute, value] of of(element))
				if (value !== undefined && value !== attribute.value) {
					attribute.value = value;
					pack.changed.add(path);
				}
	}
}

/** Keeps the comments apart that two authors, or one in two places, gave one number. */
export function settleComments(graph: PartGraph): void {
	const authors = VERSIONS.map((version) => {
		const path = graph.path(version, AUTHORS);
		const root = path && graph.versions[version].doc(path).documentElement;
		return new Map(
			(root ? elements(root) : []).map((node) => [
				node.getAttribute('id') ?? '',
				node.getAttribute('name') ?? '',
			]),
		);
	});
	const ids = new Map<string, string>();
	const known = new Map([...authors[0]!, ...authors[1]!]);
	let nextAuthor = Math.max(0, ...authors.flatMap((list) => [...list.keys()].map(Number)));
	for (const [id, name] of authors[2]!)
		if (known.has(id) && known.get(id) !== name && authors[0]!.get(id) !== name)
			ids.set(id, String(++nextAuthor));
	const isAuthor = (element: Element, name: string) =>
		(element.localName === 'cmAuthor' && name === 'id') || name === 'authorId';
	if (ids.size)
		changeEach(graph, (element) =>
			Array.from(element.attributes).flatMap((attribute) =>
				isAuthor(element, attribute.localName)
					? [[attribute, ids.get(attribute.value)] as const]
					: [],
			),
		);

	const numbers = (version: Version) =>
		graph.merged().flatMap((logical) => {
			const path = graph.path(version, logical);
			return path && COMMENTS.test(path)
				? allElements(graph.versions[version].doc(path).documentElement).filter(
						(node) => node.localName === 'cm' && node.hasAttribute('idx'),
					)
				: [];
		});
	const keyOf = (node: Element) => `${node.getAttribute('authorId')} ${node.getAttribute('idx')}`;
	const old = new Set(numbers(0).map(keyOf));
	const mine = new Set(numbers(1).map(keyOf));
	const theirs = numbers(2);
	const last = new Map<string, number>();
	for (const node of [...numbers(0), ...numbers(1), ...theirs]) {
		const author = node.getAttribute('authorId') ?? '';
		last.set(author, Math.max(last.get(author) ?? 0, Number(node.getAttribute('idx')) || 0));
	}
	const changed = new Map<string, string>();
	for (const node of theirs) {
		const key = keyOf(node);
		if (old.has(key) || !mine.has(key)) continue;
		const author = node.getAttribute('authorId') ?? '';
		const next = (last.get(author) ?? 0) + 1;
		last.set(author, next);
		changed.set(key, String(next));
	}
	if (!changed.size) return;
	changeEach(graph, (element) => {
		const index = element.getAttributeNode('idx');
		if (index) return [[index, changed.get(keyOf(element))]];
		const latest = element.localName === 'cmAuthor' && element.getAttributeNode('lastIdx');
		return latest
			? [[latest, String(last.get(element.getAttribute('id') ?? '') ?? latest.value)]]
			: [];
	});
}

/** The place of each slide in the show, and of its notes, by their names in the merge. */
export function slideNumbers(graph: PartGraph): ReadonlyMap<string, number> {
	const numbers = new Map<string, number>();
	for (const version of [1, 2, 0] as const) {
		let number = 0;
		for (const [key, path] of listed(graph, version)) {
			if (!key.startsWith('sldId ')) continue;
			number++;
			const notes = attached(graph, version, path, 'notesSlide');
			for (const part of [path, notes])
				if (part) {
					const logical = graph.logical(version, part);
					if (!numbers.has(logical)) numbers.set(logical, number);
				}
		}
	}
	return numbers;
}

/** Puts every slide of the merged show in one section, and in none twice, in the order of the show. */
export function settleSections(root: Element): void {
	const all = allElements(root);
	const inShow = (node: Element) =>
		node.localName === 'sldId' && node.parentNode?.parentNode === root;
	const sections = all.filter((node) => node.localName === 'section');
	const lists = sections.map((node) =>
		elements(node).find((child) => child.localName === 'sldIdLst'),
	);
	if (!sections.length || lists.some((list) => !list)) return;
	const entries = lists.map((list) => elements(list!));
	const sectionOf = new Map<string, number>();
	entries.forEach((own, at) => {
		for (const entry of own) {
			const id = entry.getAttribute('id') ?? '';
			if (!sectionOf.has(id)) sectionOf.set(id, at);
		}
	});
	const sample = entries.flat()[0];
	if (!sample) return;
	const template = sample.cloneNode(false) as Element;
	for (const [at, list] of lists.entries())
		for (const entry of entries[at]!) list!.removeChild(entry);
	let current = 0;
	for (const slide of all.filter(inShow)) {
		const id = slide.getAttribute('id') ?? '';
		current = Math.max(current, sectionOf.get(id) ?? current);
		const entry = template.cloneNode(false) as Element;
		entry.setAttribute('id', id);
		lists[current]!.appendChild(entry);
	}
}
