/**
 * Bringing the open deck, and every undo step of it, to a newer version of its file.
 *
 * What others changed is the difference between two readings of the file: `before`, the open deck as
 * a save would write it, and `next`, the version to show. Exactly that is applied to each state of
 * the editor. The deck on screen then shows `next`, with everything others left alone still the
 * same objects, and an undo takes back only what this person did: where both changed the same
 * thing, what others wrote stays, also when the undo step comes from before it.
 *
 * An undo step can hold things that neither reading has, such as a deleted picture. They name parts
 * of the package that was open, so they first become elements that carry what they need
 * (`PptxHandler.adoptElements`); {@link VersionRewrite.strays} lists them.
 *
 * @module editor/live/version-rewrite
 */
import { deepEqual } from '../../../opc/model-equality';
import { unmarkSlidePart } from '../../core/utils/slide-part-mark';
import type { PptxElement, PptxSlide } from '../../index';
import { cloneElement, cloneSlide } from '../render/clone';
import { readRoomLayoutName } from '../render/collaboration-layout-names';
import type { TemplateElementMap } from '../render/template-editing';
import type { IdentifiedDeck } from './deck-identity';
import { packageNames } from './part-names';
import { mergeFields, mergeVersion } from './version-merge';

type Rec = Record<string, unknown>;

export interface VersionRewriteInput {
	/** The open deck as it reads once saved. */
	readonly before: IdentifiedDeck;
	readonly next: IdentifiedDeck;
	/** The open deck as the editor has it. */
	readonly open: { readonly slides: readonly PptxSlide[]; readonly templates: TemplateElementMap };
	/** Whether the package that was open has a part of this name. */
	readonly isPart: (name: string) => boolean;
	/** The element as one of the new version; `null` when nothing of it is left. */
	readonly adopted: (element: PptxElement) => PptxElement | null | undefined;
	/** The picture of that part of the package that was open, as data. */
	readonly background: (part: string) => string | undefined;
}

export interface VersionRewrite {
	/** Slides of the editor: the live ones, or with `isStored` those of an undo step. */
	slides(slides: readonly PptxSlide[], isStored?: boolean): PptxSlide[];
	templates(templates: Readonly<TemplateElementMap>, isStored?: boolean): TemplateElementMap;
	/** Another value of the deck, such as its sections or its theme. */
	value<T>(before: T, next: T, open: T, current: T): T;
	/** The elements {@link slides} and {@link templates} met that `adopted` did not know. */
	readonly strays: readonly PptxElement[];
	/** Whether anything on the slides differs between the two versions. */
	readonly changesSlides: boolean;
}

/** `elements`, where one that is as it was in `own` stays that object, so that it is not drawn again. */
function sameObjects(elements: PptxElement[], own: readonly PptxElement[]): PptxElement[] {
	const before = new Map(own.map((element) => [element.id, element]));
	const result = elements.map((element) => {
		const old = before.get(element.id);
		return old && old !== element && deepEqual(old, element) ? old : element;
	});
	const isSame =
		result.length === own.length && result.every((element, index) => element === own[index]);
	return isSame ? (own as PptxElement[]) : result;
}

/** Every shape by id, group members too. */
function shapesById(
	elements: readonly PptxElement[] | undefined,
	into: Map<string, PptxElement> = new Map(),
): Map<string, PptxElement> {
	for (const element of elements ?? []) {
		into.set(element.id, element);
		if (element.type === 'group') shapesById(element.children, into);
	}
	return into;
}

interface Versions {
	readonly before: ReadonlyMap<string, PptxElement>;
	readonly next: ReadonlyMap<string, PptxElement>;
	readonly open: ReadonlyMap<string, PptxElement>;
	/** The top-level shapes that others changed. */
	readonly changed: ReadonlySet<string>;
}

const byId = (slides: readonly PptxSlide[]): Map<string, PptxSlide> =>
	new Map(slides.map((slide) => [slide.id, slide]));

const templateKey = (elements: readonly PptxElement[]): string =>
	elements.map(({ id }) => id).join('|');

/** Without what the place of the slide in the deck decides, and its section. */
const contentOf = (slide: PptxSlide): PptxSlide => ({
	...slide,
	slideNumber: 0,
	rId: '',
	sectionId: undefined,
	sectionName: undefined,
});

/** A slide that has no part in the new version: what it names belongs to the version before. */
function withoutPart(
	slide: PptxSlide,
	layouts: ReadonlyMap<string, string>,
	background: VersionRewriteInput['background'],
): PptxSlide {
	const own: PptxSlide = unmarkSlidePart({ ...slide, rId: '' });
	for (const key of [
		'slideId',
		'sourceSlideId',
		'rawXml',
		'packageFingerprint',
		'modernCommentPart',
		'customerData',
		'activeXControls',
		'legacyVmlElements',
		'isDirty',
	] as const)
		delete own[key];
	if (slide.backgroundImagePath !== undefined) {
		const picture = background(slide.backgroundImagePath);
		if (picture !== undefined) own.backgroundImage = picture;
		delete own.backgroundImagePath;
	}
	const layout = slide.layoutPath === undefined ? undefined : layouts.get(slide.layoutPath);
	if (layout !== undefined) own.layoutPath = layout;
	return own;
}

export function createVersionRewrite(input: VersionRewriteInput): VersionRewrite {
	const { before, next, open, isPart, adopted } = input;
	const [beforeById, nextById, openById] = [before.slides, next.slides, open.slides].map(byId);
	const strays: PptxElement[] = [];
	const layouts = new Map<string, string>();
	const changedSlides = new Set<string>();
	/** Those that others worked on, and not only on what comes before them. */
	const editedSlides = new Set<string>();
	const changedTemplates = new Set<string>();
	for (const slide of before.slides) {
		const now = nextById!.get(slide.id);
		if (!now) continue;
		if (slide.layoutPath && now.layoutPath) layouts.set(slide.layoutPath, now.layoutPath);
		if (!deepEqual(slide, now)) changedSlides.add(slide.id);
		if (!deepEqual(contentOf(slide), contentOf(now))) editedSlides.add(slide.id);
		if (!deepEqual(before.templates[slide.id], next.templates[slide.id]))
			changedTemplates.add(slide.id);
	}

	const versionsOf = (
		read: (deck: 'before' | 'next' | 'open') => readonly PptxElement[] | undefined,
	): Versions => {
		const lists = { before: read('before'), next: read('next') };
		const now = new Map((lists.next ?? []).map((element) => [element.id, element]));
		const changed = new Set<string>();
		for (const element of lists.before ?? [])
			if (!deepEqual(element, now.get(element.id))) changed.add(element.id);
		return {
			before: shapesById(lists.before),
			next: shapesById(lists.next),
			open: shapesById(read('open')),
			changed,
		};
	};
	const cache = new Map<string, Versions>();
	const cached = (key: string, make: () => Versions): Versions => {
		let versions = cache.get(key);
		if (!versions) cache.set(key, (versions = make()));
		return versions;
	};
	const slideVersions = (id: string): Versions =>
		cached(`slide ${id}`, () =>
			versionsOf(
				(deck) => ({ before: beforeById, next: nextById, open: openById })[deck]!.get(id)?.elements,
			),
		);
	const templateVersions = (id: string): Versions =>
		cached(`template ${id}`, () =>
			versionsOf((deck) => ({ before, next, open })[deck].templates[id]),
		);

	/** A slide of the new version by the template shapes it had before: these name their layout. */
	const donors = new Map<string, string>();
	for (const [id, elements] of Object.entries(before.templates))
		if (nextById!.has(id) && elements.length > 0) donors.set(templateKey(elements), id);

	const adopt = (element: PptxElement): PptxElement | undefined => {
		const own = adopted(element);
		if (own === undefined) strays.push(element);
		return own ?? undefined;
	};
	const namesBefore = new Map<PptxElement, ReadonlySet<string>>();
	/** Whether `element` names a part or a relationship that `known`, its saved state, does not. */
	const isStray = (element: PptxElement, known: PptxElement | undefined): boolean => {
		const source = element.relationshipSourcePath;
		if (source === undefined && element.type === 'text') return false;
		const names = packageNames(element, isPart);
		if (names.size === 0 && element.carriedParts === undefined) return false;
		if (!known || element.carriedParts !== undefined) return true;
		if (source !== undefined && source !== known.relationshipSourcePath) return true;
		let own = namesBefore.get(known);
		if (!own) namesBefore.set(known, (own = packageNames(known, isPart)));
		return [...names].some((name) => !own.has(name));
	};

	/** `element` in terms of the version before: what only the package of that one has is replaced. */
	const settle = (
		element: PptxElement,
		versions: Versions,
		isTop: boolean,
	): PptxElement | undefined => {
		const known = versions.before.get(element.id);
		const shown = versions.open.get(element.id);
		const isAdded = element.rawXml === undefined && known?.rawXml !== undefined;
		const stray = isStray(element, known);
		if (known && (isAdded || stray || (isTop && versions.changed.has(element.id)))) {
			// Untouched since the version before: then it is exactly what others changed.
			if (shown && deepEqual(element, shown)) return known;
			// Both changed what it shows: what others wrote stays.
			if (stray && !deepEqual(known, versions.next.get(element.id))) return known;
		}
		if (stray) return adopt(element);
		if (element.type !== 'group') return element;
		const children = settleAll(element.children, versions, false);
		return children === element.children ? element : { ...element, children };
	};
	const settleAll = (
		elements: PptxElement[],
		versions: Versions,
		isTop: boolean,
	): PptxElement[] => {
		let isSame = true;
		const settled = elements.flatMap((element) => {
			const own = settle(element, versions, isTop);
			isSame &&= own === element;
			return own ?? [];
		});
		return isSame ? elements : settled;
	};

	/** Results by what they were made of, so that a state that was prepared is rewritten at once. */
	const made = new WeakMap<object, unknown>();
	const remembered = <T extends object, R>(from: T, make: () => R): R => {
		if (made.has(from)) return made.get(from) as R;
		const known = strays.length;
		const result = make();
		// One that lacks an element is made again once that is there.
		if (strays.length === known) made.set(from, result);
		return result;
	};

	const mergeSlide = (slide: PptxSlide): PptxSlide => {
		const known = beforeById!.get(slide.id)!;
		const now = nextById!.get(slide.id)!;
		const elements = settleAll(slide.elements, slideVersions(slide.id), true);
		let result = elements === slide.elements ? slide : { ...slide, elements };
		if (changedSlides.has(slide.id)) {
			const shown = openById!.get(slide.id) as Rec | undefined;
			const own: Rec = { ...result };
			for (const key of Object.keys({ ...known, ...own })) {
				if (key === 'elements' || !shown || !deepEqual(own[key], shown[key])) continue;
				// The layout is not in the file: both versions have one that stands in.
				const isElsewhere = key === 'layoutPath' && readRoomLayoutName(slide.layoutPath);
				if (isElsewhere && known.layoutPath === now.layoutPath) continue;
				own[key] = (known as unknown as Rec)[key];
				if (own[key] === undefined) delete own[key];
			}
			const [was, is, mine] = [known, now, own as unknown as PptxSlide].map((version) => ({
				...version,
				elements: undefined as never,
			}));
			result = {
				...mergeFields(was!, is!, mine!),
				// Apart from the slide itself: what cannot be put together here is no reason to lose the rest.
				elements: sameObjects(
					mergeVersion('elements', known.elements, now.elements, elements),
					slide.elements,
				),
			};
		}
		const isCurrent =
			result.rId === now.rId &&
			result.slideId === now.slideId &&
			result.packageFingerprint === next.fingerprint &&
			result.isDirty === undefined;
		if (isCurrent) return result;
		const current: PptxSlide = { ...result, rId: now.rId, slideId: now.slideId };
		if (next.fingerprint === undefined) delete current.packageFingerprint;
		else current.packageFingerprint = next.fingerprint;
		// The flag is about the package that was open.
		delete current.isDirty;
		return current;
	};

	/** The slides of the result: those of `ids` with what others added, removed and moved. */
	const order = (ids: string[]): string[] => {
		const own = new Set(ids);
		const kept = [...ids];
		// An undo that takes a slide out leaves it when others have worked on it since.
		let previous: string | undefined;
		for (const { id } of before.slides) {
			if (!own.has(id)) {
				if (!editedSlides.has(id)) continue;
				kept.splice(previous === undefined ? 0 : kept.indexOf(previous) + 1, 0, id);
			}
			previous = id;
		}
		const stubs = (list: readonly string[]) => list.map((id) => ({ id }));
		const [was, now] = [before.slides, next.slides].map((list) => stubs(list.map(({ id }) => id)));
		return mergeVersion('slides', was!, now!, stubs(kept)).map(({ id }) => id);
	};

	return {
		strays,
		changesSlides:
			changedSlides.size > 0 || !deepEqual([...beforeById!.keys()], [...nextById!.keys()]),
		slides(slides, isStored) {
			const own = byId(slides);
			let isSame = true;
			const result = order(slides.map(({ id }) => id)).flatMap((id, index) => {
				const slide = own.get(id);
				const now = nextById!.get(id);
				let result: PptxSlide;
				if (!slide || (now && !beforeById!.has(id))) {
					if (!now) return [];
					result = isStored ? cloneSlide(now) : now;
				} else if (now) {
					result = remembered(slide, () => mergeSlide(slide));
				} else {
					const versions = slideVersions(id);
					const elements = settleAll(slide.elements, versions, true);
					result = withoutPart({ ...slide, elements }, layouts, input.background);
				}
				if (result.slideNumber !== index + 1) result = { ...result, slideNumber: index + 1 };
				isSame &&= result === slides[index];
				return result;
			});
			return isSame && result.length === slides.length ? (slides as PptxSlide[]) : result;
		},
		templates(templates, isStored) {
			let isSame = true;
			const result: TemplateElementMap = {};
			for (const id of new Set([...Object.keys(templates), ...Object.keys(next.templates)])) {
				const own = templates[id];
				const now = next.templates[id];
				if (own && !beforeById!.has(id)) {
					// A slide that an undo brings back shows its layout as the new version has it.
					const slide = donors.get(templateKey(own));
					const current = slide === undefined ? undefined : next.templates[slide];
					result[id] = current ? (isStored ? current.map(cloneElement) : current) : own;
					isSame &&= result[id] === own;
					continue;
				}
				if (!own) {
					if (!now) continue;
					isSame = false;
					result[id] = isStored ? now.map(cloneElement) : now;
					continue;
				}
				result[id] = remembered(own, () => {
					const settled = settleAll(own, templateVersions(id), true);
					return changedTemplates.has(id)
						? sameObjects(
								mergeVersion('elements', before.templates[id] ?? [], now ?? [], settled),
								own,
							)
						: settled;
				});
				isSame &&= result[id] === own;
			}
			return isSame ? (templates as TemplateElementMap) : result;
		},
		value(was, now, shown, current) {
			if (deepEqual(was, now)) return current;
			if (deepEqual(current, shown)) return now;
			return mergeVersion('', was, now, current);
		},
	};
}
