// The sections of one version of a presentation, with the slides of each.
import type { PartGraph, Version } from '../opc/merge-refs';
import { allElements } from '../opc/merge-refs';
import { gather } from '../xml/merge-sequence';
import { elements } from '../xml/xml';
import { MAIN } from './merge-ids';

export interface Section {
	id: string;
	name: string;
	element: Element;
	slides: string[];
}
export interface Layout {
	/** The slides of the show by their ids. */
	show: string[];
	sections: Section[];
	list: Element | undefined;
}
/** Slides with the place of a section for each; there is none for a slide that no section names. */
export type Places = ReadonlyMap<string, number>;

/** Stands before the first item of a list; no id has a space. */
const START = ' ';
export const idOf = (element: Element) => element.getAttribute('id') ?? '';
export const child = (parent: Element | undefined, name: string) =>
	parent && elements(parent).find(({ localName }) => localName === name);

export function readLayout(root: Element): Layout {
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
export const layoutOf = (graph: PartGraph, version: Version): Layout => {
	const path = graph.path(version, MAIN);
	return path && graph.versions[version].has(path)
		? readLayout(graph.versions[version].doc(path).documentElement)
		: { show: [], sections: [], list: undefined };
};
export const placesOf = (sections: readonly Pick<Section, 'slides'>[]): Map<string, number> => {
	const places = new Map<string, number>();
	sections.forEach(({ slides }, at) => {
		for (const id of slides) if (!places.has(id)) places.set(id, at);
	});
	return places;
};

/** `list` with the items it lacks of `other`, each after the one it follows there. */
export function withOthers(list: readonly string[], other: readonly string[]): string[] {
	const known = new Set(list);
	const added = new Map<string, string[]>();
	let after = START;
	for (const id of new Set(other))
		if (known.has(id)) after = id;
		else gather(added, after, id);
	return [...(added.get(START) ?? []), ...list.flatMap((id) => [id, ...(added.get(id) ?? [])])];
}
