/**
 * The ids of the open deck for a version of its file that was just read.
 *
 * The parser names a slide by its part and a shape by its place, so the same shape has another id
 * as soon as somebody puts one before it, and an application may rename every part. What stays is
 * `p:sldId/@id` for a slide and `p:cNvPr/@id` for a shape. Undo steps, the selection and
 * animations name things by the ids the editor has, so a new version takes those over.
 *
 * @module editor/live/deck-identity
 */
import type { PptxElement, PptxSlide } from '../../index';
import { isTemplateElementId } from '../render/element';
import { partitionTemplateElements, type TemplateElementMap } from '../render/template-editing';

/** A read version of the deck, under the ids of the editor. */
export interface IdentifiedDeck {
	readonly slides: PptxSlide[];
	readonly templates: TemplateElementMap;
	/** The part of each slide id. */
	readonly parts: ReadonlyMap<string, string>;
	/** `packageFingerprint` of the slides, which has no part in what the versions show. */
	readonly fingerprint: string | undefined;
}

type Rec = Record<string, unknown>;

/** What elements made in the editor are read as. */
const READ_AS: Partial<Record<PptxElement['type'], PptxElement['type']>> = {
	// A shape without its own outline is read as text, one made in the editor may say either.
	shape: 'text',
	image: 'picture',
	ink: 'contentPart',
};

const kindOf = ({ type, rawXml }: PptxElement): string =>
	// A shape or a text box that is filled with a picture is read as that picture.
	type === 'picture' && rawXml?.['p:nvSpPr'] ? 'text' : (READ_AS[type] ?? type);

/** Pairs the shapes that have the same `p:cNvPr/@id`; of a repeated id the first with the first. */
function pairByShapeId(
	items: readonly PptxElement[],
	known: readonly PptxElement[],
	pairs: Map<PptxElement, PptxElement>,
): void {
	const byId = new Map<string, PptxElement[]>();
	for (const element of known) {
		if (element.shapeId === undefined) continue;
		const key = `${kindOf(element)} ${element.shapeId}`;
		const same = byId.get(key);
		if (same) same.push(element);
		else byId.set(key, [element]);
	}
	for (const same of byId.values()) same.reverse();
	for (const item of items) {
		if (item.shapeId === undefined) continue;
		const match = byId.get(`${kindOf(item)} ${item.shapeId}`)?.pop();
		if (match) pairs.set(item, match);
	}
}

/**
 * Pairs `items` with `known`, group members with the members of the same group. With `inPlace` both
 * lists are the same shapes, so what has no matching id is paired by its place.
 */
function pairElements(
	items: readonly PptxElement[],
	known: readonly PptxElement[],
	inPlace: boolean,
	pairs: Map<PptxElement, PptxElement> = new Map(),
): Map<PptxElement, PptxElement> {
	const found = new Map<PptxElement, PptxElement>();
	pairByShapeId(items, known, found);
	if (inPlace) {
		const taken = new Set(found.values());
		const left = items.filter((item) => !found.has(item));
		const free = known.filter((element) => !taken.has(element));
		if (left.length === free.length) {
			for (const [index, item] of left.entries())
				if (kindOf(item) === kindOf(free[index]!)) found.set(item, free[index]!);
		}
	}
	for (const [item, match] of found) {
		pairs.set(item, match);
		if (item.type === 'group' && match.type === 'group')
			pairElements(item.children, match.children, inPlace, pairs);
	}
	return pairs;
}

/** Any new picture changes the fingerprint of a package, and with it every slide and picture. */
function forgetFingerprints(value: unknown, seen: WeakSet<object>): void {
	if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value) || seen.has(value))
		return;
	seen.add(value);
	delete (value as Rec)['packageFingerprint'];
	for (const [key, child] of Object.entries(value))
		if (!isRaw(key)) forgetFingerprints(child, seen);
}

const isRaw = (key: string): boolean => /^raw|xml$/iu.test(key);

/** Replaces every value that is an id of `ids`, wherever a slide names one of its shapes. */
function renameIds(value: unknown, ids: ReadonlyMap<string, string>, seen: WeakSet<object>): void {
	if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value) || seen.has(value))
		return;
	seen.add(value);
	const record = value as Rec;
	for (const key of Object.keys(record)) {
		const child = record[key];
		if (typeof child === 'string') {
			const id = key === 'text' ? undefined : ids.get(child);
			if (id !== undefined) record[key] = id;
		} else if (!isRaw(key)) renameIds(child, ids, seen);
	}
}

function visit(elements: readonly PptxElement[], see: (element: PptxElement) => void): void {
	for (const element of elements) {
		see(element);
		if (element.type === 'group') visit(element.children, see);
	}
}

interface Naming {
	/** The ids the slide has now: `undefined` for a slide the editor does not know. */
	readonly as: PptxSlide | undefined;
	readonly templates: readonly PptxElement[];
	readonly inPlace: boolean;
	/** For what the editor does not know; never one it has used before. */
	newId: () => string;
}

/** Gives `slide`, which nothing else holds yet, the ids of `naming.as`. */
function nameElements(slide: PptxSlide, template: PptxElement[], naming: Naming): void {
	const { as, templates, inPlace, newId } = naming;
	const pairs = pairElements(slide.elements, as?.elements ?? [], inPlace);
	pairElements(template, templates, inPlace, pairs);
	const ids = new Map<string, string>();
	const used = new Set<string>();
	const name = (element: PptxElement): void => {
		const known = pairs.get(element)?.id;
		// Edits of a template shape find their store by the start of its id.
		const isTemplate = isTemplateElementId(element.id);
		const id =
			known !== undefined && isTemplateElementId(known) === isTemplate && !used.has(known)
				? known
				: isTemplate
					? element.id
					: newId();
		used.add(id);
		if (id !== element.id) ids.set(element.id, id);
	};
	visit(slide.elements, name);
	visit(template, name);
	if (ids.size === 0) return;
	const seen = new WeakSet<object>();
	renameIds(slide, ids, seen);
	renameIds(template, ids, seen);
}

const partsOf = (slides: readonly PptxSlide[], parts: readonly string[]) =>
	new Map(slides.map((slide, index) => [slide.id, parts[index]!]));

function identify(
	parsed: PptxSlide[],
	known: (slide: PptxSlide, index: number) => PptxSlide | undefined,
	templates: Readonly<TemplateElementMap>,
	inPlace: boolean,
	newId: () => string,
): IdentifiedDeck {
	const fingerprint = parsed[0]?.packageFingerprint;
	forgetFingerprints(parsed, new WeakSet());
	const partition = partitionTemplateElements(parsed);
	const parts = partition.slides.map(({ id }) => id);
	const named: TemplateElementMap = {};
	for (const [index, slide] of partition.slides.entries()) {
		const as = known(slide, index);
		const template = partition.templateElementsBySlideId[slide.id];
		nameElements(slide, template ?? [], {
			as,
			templates: (as && templates[as.id]) ?? [],
			inPlace,
			newId,
		});
		slide.id = as?.id ?? newId();
		if (template) named[slide.id] = template;
	}
	return {
		slides: partition.slides,
		templates: named,
		parts: partsOf(partition.slides, parts),
		fingerprint,
	};
}

/**
 * `parsed`, what the open deck reads as once saved, under the ids the editor has. `undefined` when it
 * is not the same slides. Changes `parsed`.
 */
export function identifySaved(
	parsed: PptxSlide[],
	open: readonly PptxSlide[],
	templates: Readonly<TemplateElementMap>,
): IdentifiedDeck | undefined {
	if (parsed.length !== open.length) return undefined;
	return identify(parsed, (_slide, index) => open[index], templates, true, createIds());
}

/** `parsed`, a newer version of `before`, under the same ids. Changes `parsed`. */
export function identifyVersion(parsed: PptxSlide[], before: IdentifiedDeck): IdentifiedDeck {
	const byNativeId = new Map<string, PptxSlide>();
	for (const slide of before.slides)
		if (slide.slideId !== undefined && !byNativeId.has(slide.slideId))
			byNativeId.set(slide.slideId, slide);
	const known = (slide: PptxSlide): PptxSlide | undefined => {
		const match = slide.slideId === undefined ? undefined : byNativeId.get(slide.slideId);
		if (match) byNativeId.delete(slide.slideId!);
		return match;
	};
	return identify(parsed, known, before.templates, false, createIds());
}

/** Never an id that an undo step of this page can still name. */
function createIds(): () => string {
	const start = `live-${globalThis.crypto.randomUUID()}`;
	let count = 0;
	return () => `${start}-${++count}`;
}
