// The sections of a merged presentation. A section lists its slides, and PowerPoint wants every slide
// of the show in one section, in the order of the show. Two versions can each move the border between
// two sections in a way that does not fit the other: then the merge asks whose sections to take.
import type { MergeRun } from '../opc/merge-graph';
import { VERSIONS, allElements, type PartGraph, type Version } from '../opc/merge-refs';
import { describeOverlap, type MergeOverlapStep } from '../text/merge-overlap';
import { gather } from '../xml/merge-sequence';
import { elements } from '../xml/xml';
import { MAIN } from './merge-ids';

interface Section {
	id: string;
	name: string;
	element: Element;
	slides: string[];
}
interface Layout {
	/** The slides of the show by their ids. */
	show: string[];
	sections: Section[];
	list: Element | undefined;
}
/** Slides with the place of a section for each; there is none for a slide that no section names. */
type Places = ReadonlyMap<string, number>;

const MAX_NAMES = 3;
/** Stands before the first item of a list; no id has a space. */
const START = ' ';
const idOf = (element: Element) => element.getAttribute('id') ?? '';
const child = (parent: Element | undefined, name: string) =>
	parent && elements(parent).find(({ localName }) => localName === name);

function readLayout(root: Element): Layout {
	const list = allElements(root).find(({ localName }) => localName === 'sectionLst');
	const slides = child(root, 'sldIdLst');
	return {
		list,
		show: (slides ? elements(slides) : []).map(idOf),
		sections: (list ? elements(list) : [])
			.filter(({ localName }) => localName === 'section')
			.map((element) => {
				const own = child(element, 'sldIdLst');
				return {
					element,
					id: idOf(element),
					name: element.getAttribute('name') ?? '',
					slides: (own ? elements(own) : []).map(idOf),
				};
			}),
	};
}
const layoutOf = (graph: PartGraph, version: Version): Layout => {
	const path = graph.path(version, MAIN);
	return path && graph.versions[version].has(path)
		? readLayout(graph.versions[version].doc(path).documentElement)
		: { show: [], sections: [], list: undefined };
};
const placesOf = (sections: readonly Pick<Section, 'slides'>[]): Map<string, number> => {
	const places = new Map<string, number>();
	sections.forEach(({ slides }, at) => {
		for (const id of slides) if (!places.has(id)) places.set(id, at);
	});
	return places;
};

/** Whether the sections come in the order of the show; slides without one do not matter. */
function isInOrder(show: readonly string[], places: Places): boolean {
	let last = 0;
	return show.every((id) => {
		const place = places.get(id) ?? last;
		const isNext = place >= last;
		last = place;
		return isNext;
	});
}
/** The most slides that can keep their section while the others follow the slide before them. */
function longestInOrder(show: readonly string[], places: Places): Map<string, number> {
	const ids = new Set(show.filter((id) => places.has(id)));
	const before = new Map<string, string | undefined>();
	/** The last slide of the best run of each length. */
	const ends: string[] = [];
	for (const id of ids) {
		let [low, high] = [0, ends.length];
		while (low < high) {
			const middle = (low + high) >> 1;
			if (places.get(ends[middle]!)! <= places.get(id)!) low = middle + 1;
			else high = middle;
		}
		before.set(id, ends[low - 1]);
		ends[low] = id;
	}
	const kept = new Map<string, number>();
	for (let id = ends.at(-1); id !== undefined; id = before.get(id)) kept.set(id, places.get(id)!);
	return kept;
}
/** A place for every slide: that in `fixed`, else the nearest to the wanted one that fits there. */
function fit(show: readonly string[], fixed: Places, wanted: Places): Map<string, number> {
	const limits: number[] = [];
	let limit = Number.POSITIVE_INFINITY;
	for (let at = show.length - 1; at >= 0; at--) {
		limit = fixed.get(show[at]!) ?? limit;
		limits[at] = limit;
	}
	const places = new Map<string, number>();
	let last = 0;
	show.forEach((id, at) => {
		last = fixed.get(id) ?? Math.min(Math.max(wanted.get(id) ?? last, last), limits[at]!);
		places.set(id, last);
	});
	return places;
}

/** Writes the slides of the show into the lists of the sections. */
function write(
	root: Element,
	sections: readonly Element[],
	places: Places,
	show: readonly string[],
) {
	const document = root.ownerDocument;
	const lists = sections.map((section) => {
		const prefix = section.tagName.slice(0, section.tagName.lastIndexOf(':') + 1);
		const create = (name: string) =>
			document.createElementNS(section.namespaceURI, `${prefix}${name}`);
		let list = child(section, 'sldIdLst');
		if (list) for (const entry of elements(list)) list.removeChild(entry);
		else list = section.insertBefore(create('sldIdLst'), section.firstChild) as Element;
		return { list, create };
	});
	for (const id of show) {
		const { list, create } = lists[places.get(id)!]!;
		const entry = create('sldId');
		entry.setAttribute('id', id);
		list.appendChild(entry);
	}
}

/** Puts every slide of each version in one section, as other programs do not always do. */
export function prepareSections(graph: PartGraph): void {
	for (const version of VERSIONS) {
		const { show, sections, list } = layoutOf(graph, version);
		if (!list || !sections.length) continue;
		if (sections.flatMap(({ slides }) => slides).join() === show.join()) continue;
		const places = placesOf(sections);
		const root = list.ownerDocument.documentElement;
		write(
			root,
			sections.map(({ element }) => element),
			fit(show, longestInOrder(show, places), new Map()),
			show,
		);
		graph.versions[version].changed.add(graph.path(version, MAIN)!);
	}
}

/** Whether `next` only moved items that no version has together. */
function isSameOrder(
	before: readonly string[],
	next: readonly string[],
	versions: readonly (readonly string[])[],
): boolean {
	return versions.every((version) => {
		const own = new Set(version);
		return before.filter((id) => own.has(id)).join() === next.filter((id) => own.has(id)).join();
	});
}
/** `list` with the items it lacks of `other`, each after the one it follows there. */
function withOthers(list: readonly string[], other: readonly string[]): string[] {
	const known = new Set(list);
	const added = new Map<string, string[]>();
	let after = START;
	for (const id of new Set(other))
		if (known.has(id)) after = id;
		else gather(added, after, id);
	return [...(added.get(START) ?? []), ...list.flatMap((id) => [id, ...(added.get(id) ?? [])])];
}
const placesIn = (order: readonly string[], sections: readonly Section[]) => {
	const at = new Map(order.map((id, place) => [id, place]));
	return new Map(
		sections.flatMap(({ id, slides }) =>
			at.has(id) ? slides.map((slide) => [slide, at.get(id)!] as const) : [],
		),
	);
};

/** The slides of each section by their numbers in the show, such as `Intro: 1-3, 5`. */
function preview({ show, sections }: Layout): string {
	const numbers = new Map(show.map((id, at) => [id, at + 1]));
	return sections
		.map(({ name, slides }) => {
			const runs: [number, number][] = [];
			for (const id of slides) {
				const number = numbers.get(id);
				const last = runs.at(-1);
				if (number === undefined) continue;
				if (last && last[1] + 1 === number) last[1] = number;
				else runs.push([number, number]);
			}
			const shown = runs.map(([from, to]) => (from === to ? `${from}` : `${from}-${to}`));
			return `${name}: ${shown.join(', ')}`.trim();
		})
		.join('\n');
}

/** The sections with a slide whose place does not fit that of a slide before it. */
function placeOf(sections: readonly Section[], show: readonly string[]): MergeOverlapStep[] {
	const found = new Set<number>();
	const all = new Map<string, number[]>();
	sections.forEach(({ slides }, at) => {
		for (const id of slides) gather(all, id, at);
	});
	let last = 0;
	for (const id of show) {
		const own = all.get(id) ?? [];
		if (own.length > 1) for (const at of own) found.add(at);
		if (own[0] !== undefined && own[0] < last) found.add(own[0]).add(last);
		last = Math.max(last, ...own);
	}
	return [...found]
		.sort((a, b) => a - b)
		.slice(0, MAX_NAMES)
		.map((at) => ({ kind: 'section', name: sections[at]!.name }));
}

/** Removes the sections with the extension that holds them. */
function removeList(list: Element): void {
	let node = list;
	for (let up = node.parentNode as Element | null; up; up = node.parentNode as Element | null) {
		up.removeChild(node);
		if (!/^ext(?:Lst)?$/u.test(up.localName) || elements(up).length) return;
		node = up;
	}
}

/** Puts every slide of the merged show in one section, or asks whose sections to take. */
export function settleSections(root: Element, run: MergeRun): void {
	const merged = readLayout(root);
	const { list, sections } = merged;
	if (!list || !sections.length) return;
	const slideList = child(root, 'sldIdLst');
	const setShow = (order: readonly string[]) => {
		const entries = new Map((slideList ? elements(slideList) : []).map((own) => [idOf(own), own]));
		for (const id of order) slideList!.appendChild(entries.get(id)!);
	};
	const { show } = merged;
	const versions = VERSIONS.map((version) => layoutOf(run.graph, version));
	const [, mine, theirs] = versions as [Layout, Layout, Layout];
	const shows = [mine.show, theirs.show];

	const shown = new Set(show);
	const named = sections.flatMap(({ slides }) => slides.filter((id) => shown.has(id)));
	const isOnce = new Set(named).size === named.length;
	const places = placesOf(sections);
	const settle = (order: readonly string[], elementsOf: readonly Element[], own: Places) =>
		write(root, elementsOf, fit(order, own, new Map()), order);
	const inFile = sections.map(({ element }) => element);
	if (isOnce) {
		if (isInOrder(show, places)) return settle(show, inFile, places);
		// Two new slides, or two new sections, at one place: neither version says which is first.
		let last = 0;
		const ranked = show.map((id) => ({ id, place: (last = places.get(id) ?? last) }));
		const next = ranked.sort((a, b) => a.place - b.place).map(({ id }) => id);
		if (isSameOrder(show, next, shows)) {
			setShow(next);
			return settle(next, inFile, places);
		}
		const ids = sections.map(({ id }) => id);
		const used = [...new Set(show.flatMap((id) => places.get(id) ?? []))].map((at) => ids[at]!);
		const order = withOthers(used, ids);
		const own = placesIn(order, sections);
		if (
			new Set(ids).size === ids.length &&
			isInOrder(show, own) &&
			isSameOrder(
				ids,
				order,
				[mine, theirs].map((version) => version.sections.map(({ id }) => id)),
			)
		) {
			const byId = new Map(sections.map(({ id, element }) => [id, element]));
			const ordered = order.map((id) => byId.get(id)!);
			for (const element of ordered) list.appendChild(element);
			return settle(show, ordered, own);
		}
	}

	const place = placeOf(sections, show);
	const side = run.choose(
		describeOverlap({
			part: run.shownPath(MAIN),
			path: 'sections',
			place,
			content: versions.map((version) =>
				version.list ? { text: preview(version), properties: [] } : undefined,
			),
			source: versions.map((version) => [
				version.show,
				version.sections.map(({ id, name, slides }) => [id, name, slides]),
			]),
		}),
		`${MAIN}: both versions moved slides between the same sections`,
	);
	if (!side) return;
	const [own, other] = side === 'mine' ? [mine, theirs] : [theirs, mine];
	if (!own.list || !own.sections.length) return removeList(list);
	// The sections of the chosen version, and what the other added beside them.
	const byId = new Map(sections.map(({ id, element }) => [id, element]));
	for (const { id, element } of own.sections)
		if (!byId.has(id)) byId.set(id, root.ownerDocument.importNode(element, true) as Element);
	const ids = own.sections.map(({ id }) => id);
	const order = withOthers(
		ids,
		sections.map(({ id }) => id),
	);
	const fixed = new Map([...placesIn(order, own.sections)].filter(([id]) => shown.has(id)));
	const next = isInOrder(show, fixed)
		? show
		: withOthers(
				own.show.filter((id) => shown.has(id)),
				show,
			);
	const found = fit(next, fixed, placesIn(order, other.sections));
	setShow(next);
	const ordered = order.map((id) => byId.get(id)!);
	for (const element of ordered) list.appendChild(element);
	write(root, ordered, found, next);
	// A section that only the other version has goes with the slides it had there.
	const filled = new Set(found.values());
	order.forEach((id, at) => {
		const isLeft = other.sections.some((section) => section.id === id && section.slides.length);
		if (!filled.has(at) && !ids.includes(id) && isLeft) list.removeChild(byId.get(id)!);
	});
}
