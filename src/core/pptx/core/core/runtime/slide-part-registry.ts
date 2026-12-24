/**
 * Which part of the open package holds which slide of the editor.
 *
 * A loaded slide has its part path as its id. A slide made in the editor has an id of its own, and
 * its first save gives it a part. That save used to put the path in the slide's id, under an editor
 * that held the slide by its first id: a text edit, a crop or typed notes then belonged to no slide,
 * and a copy taken before the save was written as yet another part. Now the id stays and this
 * remembers the part. The save works on views: a shallow copy with the part path as its id. Loaded
 * slides are passed as they are.
 *
 * A deleted slide's part leaves the package with the next save. It is kept here, so that an undo of
 * the deletion brings back the same part, with its relationships.
 */
import type JSZip from 'jszip';
import { relationshipsPartFor } from '../../../../opc/relationships';
import type { PptxSlide, XmlObject } from '../../types';
import { isTemplateElementId } from '../../utils/group-ops';
import { markSlidePart, slideOrigin, slidePartMark } from '../../utils/slide-part-mark';

/** The parts of the package this keeps in step: the caches of the runtime that owns it. */
export interface SlidePartStore {
	readonly zip: JSZip;
	readonly slideMap: Map<string, XmlObject>;
	readonly slideRelsMap: Map<string, Map<string, string>>;
}

export interface RemovedSlideIds {
	/** The relationship of the presentation part. */
	readonly rId: string | undefined;
	/** `p:sldId/@id`, which sections and zooms name the slide by. */
	readonly sldId: string | undefined;
}

interface RemovedPart extends RemovedSlideIds {
	readonly xml: XmlObject | undefined;
	readonly entry: JSZip.JSZipObject | null;
	readonly relationships: ReadonlyMap<string, string> | undefined;
	readonly relationshipsEntry: JSZip.JSZipObject | null;
}

/** `slide3` is a position in the deck, not a name: SDK callers use it again for another slide. */
const POSITION_ID = /^slide\d+$/u;

export interface SlidePartPlan {
	/** The slides to write, in order; each has its part as its id, except the ones without a part. */
	readonly slides: PptxSlide[];
	/** Give the editor's slides what the save set on their views. Also after a failed save. */
	finish(): void;
}

export class SlidePartRegistry {
	/** Parts by slide id. Two slides of one deck can have the same id. */
	readonly #parts = new Map<string, string[]>();
	readonly #owners = new Map<string, string>();
	readonly #removed = new Map<string, RemovedPart>();
	/** The editor's id of each slide in the save that runs now. */
	#ids = new WeakMap<PptxSlide, string>();
	#deckIds: ReadonlySet<string> = new Set();
	#keepsRemoved = true;

	clear(): void {
		this.#parts.clear();
		this.#owners.clear();
		this.#removed.clear();
	}

	/**
	 * Go on from the handler that this deck was open in. Its package was saved and opened again here,
	 * so the parts have the same names, but the editor still has its own slides. `isNew` tells the
	 * parts that got the name of a deleted slide's part while the package was closed.
	 */
	continueFrom(previous: SlidePartRegistry, isNew: (part: string) => boolean): void {
		for (const [id, parts] of previous.#parts) {
			const known = parts.filter((part) => !isNew(part));
			if (known.length) this.#parts.set(id, known);
		}
		for (const [part, id] of previous.#owners) if (!isNew(part)) this.#owners.set(part, id);
		for (const [part, removed] of previous.#removed)
			if (!isNew(part)) this.#removed.set(part, removed);
		this.#deckIds = previous.#deckIds;
	}

	/** The editor goes on with a deck it had open before: `parts` holds the part of each slide id. */
	nameSlides(parts: ReadonlyMap<string, string>): void {
		this.clear();
		for (const [id, part] of parts) {
			this.#parts.set(id, [part]);
			this.#owners.set(part, id);
		}
		this.#deckIds = new Set(parts.keys());
	}

	/** The part of the slide with this id: the id itself for a loaded slide or an unsaved one. */
	partOf(id: string): string {
		return this.#parts.get(id)?.at(-1) ?? id;
	}

	/** The id that the editor has for the slide in this part. */
	idOf(part: string): string {
		const owner = this.#owners.get(part);
		return owner !== undefined && this.#deckIds.has(owner) ? owner : part;
	}

	/**
	 * Assign the slides of one save to their parts. `room` holds the ids of slides that are private
	 * copies already (a shared session): those are changed in place, and the session itself decides
	 * what comes back.
	 */
	async plan(
		store: SlidePartStore,
		slides: PptxSlide[],
		room?: readonly string[],
	): Promise<SlidePartPlan> {
		this.#ids = new WeakMap();
		this.#deckIds = new Set(room ?? slides.map(({ id }) => id));
		this.#keepsRemoved = !room;
		const claimed = new Set<string>();
		// A slide that says itself which part it has goes before one that only has the id.
		const parts = slides.map((slide, index) => {
			const id = room?.[index] ?? slide.id;
			const known = id === slide.id ? slidePartMark(slide) : slide.id;
			if (!known || claimed.has(known)) return undefined;
			if (id === slide.id && !this.#parts.get(id)?.includes(known)) return undefined;
			claimed.add(known);
			return known;
		});
		for (const [index, slide] of slides.entries()) {
			const part = parts[index] ?? this.#partById(store, slide.id, claimed);
			if (!part) continue;
			parts[index] = part;
			claimed.add(part);
		}

		const pairs: { live: PptxSlide; view: PptxSlide; before: PptxSlide }[] = [];
		const views: PptxSlide[] = [];
		for (const [index, live] of slides.entries()) {
			const id = room?.[index] ?? live.id;
			let part = parts[index];
			if (part && !store.slideMap.has(part)) {
				if (!this.#keepsRemoved || !(await this.#restore(store, part))) part = undefined;
			}
			if (!part) {
				for (const source of [slidePartMark(live), live.sourceSlideId]) {
					const from = source === undefined ? undefined : this.partOf(source);
					if (this.#keepsRemoved && from && !store.slideMap.has(from))
						await this.#restore(store, from);
				}
			}
			// An id can look like the path of a part that another slide has by now.
			const viewId = part ?? (store.slideMap.has(live.id) ? `unsaved-slide-${index}` : live.id);
			if (room || (part && part === live.id)) {
				live.id = viewId;
				this.#ids.set(live, id);
				views.push(live);
				if (!room && slideOrigin(live)) pairs.push({ live, view: live, before: { ...live } });
				continue;
			}
			const rId = part ? this.#removed.get(part)?.rId : undefined;
			const view = { ...live, id: viewId, ...(rId && { rId }) };
			this.#ids.set(view, id);
			views.push(view);
			pairs.push({ live, view, before: { ...live, id: viewId } });
		}
		return {
			slides: views,
			finish: () => {
				for (const { live, view, before } of pairs) {
					if (view !== live) this.#adopt(live, view, before);
					const origin = slideOrigin(live);
					if (origin) this.#adoptOrigin(origin, view, before);
				}
			},
		};
	}

	/** Called when a slide got a new part. `slide` has the part as its id. */
	attached(slide: PptxSlide): void {
		const id = this.#ids.get(slide) ?? slide.id;
		const part = slide.id;
		this.#parts.set(id, [...(this.#parts.get(id) ?? []).filter((known) => known !== part), part]);
		this.#owners.set(part, id);
		markSlidePart(slide, part);
	}

	/** Whether a new part for `slide` must not have this name. */
	isReserved(part: string, slide: PptxSlide): boolean {
		// Elements of a slide that comes back in a shared session find their relationships by this
		// name, in the package as it was opened. So not even that slide gets it again.
		if (!this.#keepsRemoved && this.#removed.has(part)) return true;
		if (this.#ids.get(slide) === part) return false;
		return this.#removed.has(part) || this.#parts.has(part) || this.#deckIds.has(part);
	}

	/** Relationship ids of deleted slides, which custom shows can name when a slide comes back. */
	reservedRelationshipIds(): string[] {
		return [...this.#removed.values()].flatMap(({ rId }) => rId ?? []);
	}

	/**
	 * The `p:sldId/@id` that a slide had before it was deleted, by its part and by its relationship
	 * id: in a shared session it comes back in another part.
	 */
	removedSldIds(): ReadonlyMap<string, string> {
		const ids = new Map<string, string>();
		for (const [part, { rId, sldId }] of this.#removed) {
			if (!sldId) continue;
			ids.set(part, sldId);
			if (rId) ids.set(rId, sldId);
		}
		return ids;
	}

	/** What the relationships of deleted slides point at: the names of those parts stay taken. */
	*removedTargets(): Iterable<string> {
		for (const { relationships } of this.#removed.values())
			if (relationships) yield* relationships.values();
	}

	/** Relationship tables of deleted slides: an element cut from one can be pasted after a save. */
	removedRelationships(): ReadonlyMap<string, JSZip.JSZipObject> {
		const entries = new Map<string, JSZip.JSZipObject>();
		for (const [part, { relationshipsEntry }] of this.#removed)
			if (relationshipsEntry) entries.set(part, relationshipsEntry);
		return entries;
	}

	/** Called before the part of a deleted slide leaves the package. */
	removing(store: SlidePartStore, part: string, ids: RemovedSlideIds): void {
		if (!this.#keepsRemoved) {
			const id = this.#owners.get(part);
			this.#owners.delete(part);
			const rest = id === undefined ? [] : this.#parts.get(id)!.filter((known) => known !== part);
			if (id !== undefined && rest.length) this.#parts.set(id, rest);
			else if (id !== undefined) this.#parts.delete(id);
			// Its names stay taken, but the session itself decides what comes back.
			this.#removed.set(part, {
				...ids,
				xml: undefined,
				entry: null,
				relationships: undefined,
				relationshipsEntry: null,
			});
			return;
		}
		const before = this.#removed.get(part);
		this.#removed.set(part, {
			rId: ids.rId ?? before?.rId,
			sldId: ids.sldId ?? before?.sldId,
			xml: store.slideMap.get(part),
			entry: store.zip.file(part),
			relationships: store.slideRelsMap.get(part),
			relationshipsEntry: store.zip.file(relationshipsPartFor(part)),
		});
	}

	#partById(store: SlidePartStore, id: string, claimed: ReadonlySet<string>): string | undefined {
		const free = (part: string) => !claimed.has(part);
		const own = POSITION_ID.test(id) ? undefined : this.#parts.get(id)?.find(free);
		if (own) return own;
		if (this.#parts.has(id) || !free(id)) return undefined;
		// The part of another slide of this deck. Without that slide, the deck was read again from
		// the saved package, where every slide has its part path as its id.
		const owner = this.#owners.get(id);
		if (owner !== undefined && !POSITION_ID.test(owner) && this.#deckIds.has(owner)) {
			return undefined;
		}
		return store.slideMap.has(id) || this.#removed.has(id) ? id : undefined;
	}

	async #restore(store: SlidePartStore, part: string): Promise<boolean> {
		const removed = this.#removed.get(part);
		if (!removed?.xml) return false;
		const xml = await removed.entry?.async('string');
		const relationships = await removed.relationshipsEntry?.async('string');
		store.slideMap.set(part, removed.xml);
		if (removed.relationships) store.slideRelsMap.set(part, new Map(removed.relationships));
		if (xml !== undefined) store.zip.file(part, xml, { createFolders: false });
		if (relationships !== undefined)
			store.zip.file(relationshipsPartFor(part), relationships, { createFolders: false });
		return true;
	}

	#adoptOrigin(origin: PptxSlide, view: PptxSlide, before: PptxSlide): void {
		// The saved copy has the template shapes too, which the editor keeps elsewhere.
		const own = (slide: PptxSlide) => slide.elements.filter(({ id }) => !isTemplateElementId(id));
		const elements = own(before);
		const saved = own(view);
		const same = elements.length === origin.elements.length && saved.length === elements.length;
		// One element can have text that is still being typed; the others are adopted all the same.
		const adopted = same
			? origin.elements.map((element, index) =>
					element === elements[index] ? saved[index]! : element,
				)
			: origin.elements;
		const changed = adopted.some((element, index) => element !== origin.elements[index]);
		this.#adopt(
			origin,
			{ ...view, elements: changed ? adopted : origin.elements },
			{ ...before, elements: origin.elements },
		);
	}

	/**
	 * What a save sets on a slide is needed by the next one: the relationship id, the XML that its
	 * relationship ids refer to, elements that got their own copy. A value that the editor changed
	 * while the save ran stays.
	 */
	#adopt(live: PptxSlide, view: PptxSlide, before: PptxSlide): void {
		// The save failed before the new part was complete: the next one starts again.
		if (view.id !== before.id && !this.#owners.has(view.id)) return;
		const current = live as unknown as Record<string, unknown>;
		const saved = view as unknown as Record<string, unknown>;
		const start = before as unknown as Record<string, unknown>;
		for (const key of new Set([...Object.keys(start), ...Object.keys(saved)])) {
			if (key === 'id' || saved[key] === start[key] || current[key] !== start[key]) continue;
			if (key in saved) current[key] = saved[key];
			else delete current[key];
		}
		if (this.#owners.has(view.id)) markSlidePart(live, view.id);
	}
}
