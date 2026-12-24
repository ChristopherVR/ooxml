// The sections of a merged presentation. A section lists its slides, and PowerPoint wants every slide
// of the show in one section, in the order of the show. Two versions can each move the border between
// two sections in a way that does not fit the other: then the merge asks whose sections to take.
import type { MergeRun } from '../opc/merge-graph';
import { VERSIONS, type PartGraph } from '../opc/merge-refs';
import { describeOverlap } from '../text/merge-overlap';
import { elements } from '../xml/xml';
import { MAIN } from './merge-ids';
import { arrange, contestedSlides, namedSections, preview } from './merge-section-choice';
import {
	type Layout,
	type Places,
	type Section,
	child,
	idOf,
	layoutOf,
	placesOf,
	readLayout,
	withOthers,
} from './merge-section-layout';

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
const placesIn = (order: readonly string[], sections: readonly Section[]) => {
	const at = new Map(order.map((id, place) => [id, place]));
	return new Map(
		sections.flatMap(({ id, slides }) =>
			at.has(id) ? slides.map((slide) => [slide, at.get(id)!] as const) : [],
		),
	);
};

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
	const listed = sections.flatMap(({ slides }) => slides.filter((id) => shown.has(id)));
	const isOnce = new Set(listed).size === listed.length;
	const places = placesOf(sections);
	// A slide that came back with a choice about it goes where the version that has it, has it.
	const homes = homesOf(versions, sections);
	const settle = (order: readonly string[], elementsOf: readonly Element[], own: Places) => {
		const at = new Map(elementsOf.map((element, index) => [idOf(element), index]));
		const wanted = new Map([...homes].map(([id, section]) => [id, at.get(section)!]));
		write(root, elementsOf, fit(order, own, wanted), order);
	};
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

	const contested = contestedSlides(merged);
	const named = namedSections(merged, [mine, theirs], contested);
	const side = run.choose(
		describeOverlap({
			part: run.shownPath(MAIN),
			path: 'sections',
			place: [...named.values()].map((name) => ({ kind: 'section', name })),
			content: versions.map((version) =>
				version.list ? { text: preview(version, versions[0]!, show), properties: [] } : undefined,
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
	const byId = new Map(sections.map(({ id, element }) => [id, element]));
	for (const { element } of sections) list.removeChild(element);
	const next: string[] = [];
	const fixed = new Map<string, number>();
	const ordered: Element[] = [];
	for (const { id, slides } of arrange(merged, own, contested, new Set(named.keys()), homes)) {
		const known = own.sections.find((section) => section.id === id);
		// A section that only the other version has goes with the slides it had there.
		const isLeft = other.sections.some((section) => section.id === id && section.slides.length);
		if (!slides.length && !(byId.has(id) && (known || !isLeft))) continue;
		for (const slide of slides) fixed.set(slide, ordered.length);
		next.push(...slides);
		const element =
			byId.get(id) ?? (root.ownerDocument.importNode(known!.element, true) as Element);
		ordered.push(list.appendChild(element));
	}
	setShow(next);
	write(root, ordered, fixed, next);
}

/** For the slides that no merged section has: the section, of those left, where a version has each. */
function homesOf(versions: readonly Layout[], sections: readonly Section[]): Map<string, string> {
	const [base, mine, theirs] = versions;
	const places = placesOf(sections);
	const left = new Set(sections.map(({ id }) => id));
	const homes = new Map<string, string>();
	for (const version of [base!, theirs!, mine!])
		for (const { id, slides } of version.sections)
			if (left.has(id)) for (const slide of slides) if (!places.has(slide)) homes.set(slide, id);
	return homes;
}
