// What a choice between the sections of two versions is about, and what it gives. The slides that do
// not fit together go where the chosen version has them, and the sections they are in take its
// order; every other section keeps what the merge made of it.
import { type Layout, type Section, placesOf, withOthers } from './merge-section-layout';

/** The slides that are in two sections, or in one that does not fit the place of another slide. */
export function contestedSlides({ show, sections }: Layout): Set<string> {
	const places = placesOf(sections);
	const found = new Set<string>();
	const seen = new Set<string>();
	for (const { slides } of sections)
		for (const id of slides)
			if (seen.has(id)) found.add(id);
			else seen.add(id);
	let last = 0;
	for (const id of show) {
		const place = places.get(id) ?? last;
		if (place < last) found.add(id);
		last = Math.max(last, place);
	}
	last = Number.POSITIVE_INFINITY;
	for (const id of [...show].reverse()) {
		const place = places.get(id) ?? last;
		if (place > last) found.add(id);
		last = Math.min(last, place);
	}
	return found;
}

const idsOf = (sections: readonly Section[]): string[] => [
	...new Set(sections.map(({ id }) => id)),
];
/** The merged order of the sections with those in `named` as in the chosen version. */
function orderOf(merged: Layout, own: Layout, named: ReadonlySet<string>): string[] {
	const ids = idsOf(own.sections);
	const order = withOthers(idsOf(merged.sections), ids);
	const mine = ids.filter((id) => named.has(id));
	const isMine = new Set(mine);
	let at = 0;
	return order.map((id) => (isMine.has(id) ? mine[at++]! : id));
}

/** The sections, by their ids, that a choice of either version changes, with their names. */
export function namedSections(
	merged: Layout,
	versions: readonly Layout[],
	contested: ReadonlySet<string>,
): Map<string, string> {
	const layouts = [merged, ...versions];
	const named = new Set<string>();
	for (const { sections } of layouts)
		for (const { id, slides } of sections)
			if (slides.some((slide) => contested.has(slide))) named.add(id);
	// A section between two that change places moves too, where that is what neither version has.
	const orders = layouts.map(({ sections }) => idsOf(sections));
	for (let count = -1; count !== named.size;) {
		count = named.size;
		for (const [at, own] of versions.entries()) {
			const next = orderOf(merged, own, named);
			const known = [orders[0]!, orders[at + 1]!].map(
				(ids) => new Map(ids.map((id, place) => [id, place])),
			);
			for (const [place, a] of next.entries())
				for (const b of next.slice(place + 1)) {
					if (named.has(a) === named.has(b)) continue;
					const both = known.filter((places) => places.has(a) && places.has(b));
					if (both.length && both.every((places) => places.get(a)! > places.get(b)!))
						named.add(a).add(b);
				}
		}
	}
	const names = new Map(
		[...layouts].reverse().flatMap(({ sections }) => sections.map(({ id, name }) => [id, name])),
	);
	const all = versions.reduce((ids, own) => withOthers(ids, idsOf(own.sections)), orders[0]!);
	return new Map(all.filter((id) => named.has(id)).map((id) => [id, names.get(id) ?? '']));
}

/**
 * The sections in their order with the slides of each, when `own` is chosen. `homes` has a section
 * for slides without one.
 */
export function arrange(
	merged: Layout,
	own: Layout,
	contested: ReadonlySet<string>,
	named: ReadonlySet<string>,
	homes: ReadonlyMap<string, string>,
): { id: string; slides: string[] }[] {
	const order = orderOf(merged, own, named);
	const sectionOf = ({ sections }: Layout) => {
		const found = new Map<string, string>();
		for (const { id, slides } of sections)
			for (const slide of slides) if (!found.has(slide)) found.set(slide, id);
		return found;
	};
	const [here, chosen] = [sectionOf(merged), sectionOf(own)];
	const lists = new Map(order.map((id) => [id, [] as string[]]));
	const places = new Map<string, string>();
	let last = order[0]!;
	for (const slide of merged.show) {
		last =
			(contested.has(slide) ? chosen.get(slide) : undefined) ??
			here.get(slide) ??
			homes.get(slide) ??
			last;
		places.set(slide, last);
	}
	const shown = new Set(merged.show);
	const ownShow = withOthers(
		own.show.filter((id) => shown.has(id)),
		merged.show,
	);
	for (const [show, isNamed] of [
		[merged.show, false],
		[ownShow, true],
	] as const)
		for (const slide of show) {
			const id = places.get(slide)!;
			if (named.has(id) === isNamed) lists.get(id)!.push(slide);
		}
	return [...lists].map(([id, slides]) => ({ id, slides }));
}

/**
 * The slides of each section, such as `Intro: 1-3, 5`. A slide has the number it had in the opened
 * file, so that one that moved is seen; those that were added have the numbers after these.
 */
export function preview(
	{ show, sections }: Layout,
	opened: Layout,
	merged: readonly string[],
): string {
	const numbers = new Map(
		[...new Set([...opened.show, ...merged])].map((id, at) => [id, at + 1] as const),
	);
	const shown = new Set(show);
	return sections
		.map(({ name, slides }) => {
			const runs: [number, number][] = [];
			for (const id of slides) {
				const number = shown.has(id) ? numbers.get(id) : undefined;
				const last = runs.at(-1);
				if (number === undefined) continue;
				if (last && last[1] + 1 === number) last[1] = number;
				else runs.push([number, number]);
			}
			const list = runs.map(([from, to]) => (from === to ? `${from}` : `${from}-${to}`));
			return `${name}: ${list.join(', ')}`.trim();
		})
		.join('\n');
}
