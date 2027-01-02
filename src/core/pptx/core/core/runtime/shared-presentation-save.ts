import type JSZip from 'jszip';
import { relationshipsPartFor } from '../../../../opc/relationships';
import type { ElementCopySource } from '../../carried/copy-source';
import type { PptxElement, PptxSlide, XmlObject } from '../../types';
import { isTemplateElementId } from '../../utils/group-ops';
import {
	containsSharedModel,
	isReceived,
	isSharedSlide,
	notesObjects,
	originsOf,
	shareModel,
	type AddLayout,
	type SharedParts,
	type ValueOrigins,
} from '../../utils/shared-model';
import { withSlidePartOf } from '../../utils/slide-part-mark';
import { remapPartPaths } from '../builders/duplicate-slide-parts';
import { applyPartBinding, type Binding } from './element-part-binding';
import { elementRelationshipIds, type EnvelopeCopies } from './element-relationship-ids';
import { packageSaveCopy } from './package-save-copy';
import { olePartPath } from './save-shape-xml-ole';
import { continueOwnFacts, guardSharedContent, type LeftOutValue } from './shared-content-guard';
import { SlideFingerprintPass } from './slide-fingerprint';

interface LocalSlide {
	readonly fingerprint: string;
	readonly saved: PptxSlide;
	readonly parts?: ReadonlyMap<string, string>;
	readonly bindings?: ReadonlyMap<string, Binding>;
}

// An element copy can have the very same source chart as its sibling. Keep the
// allocation by element, and invalidate it on a new source or a changed set of ids.
function bindingKey(element: PptxElement): string {
	return JSON.stringify([
		element.id,
		element.type,
		element.relationshipSourcePath,
		[...elementRelationshipIds(element)].sort(),
		element.type === 'chart' ? element.chartData?.chartPartPath : undefined,
		element.type === 'ole'
			? [element.oleTarget, element.previewImagePath, element.isLinked]
			: undefined,
		element.type === 'picture' || element.type === 'image'
			? [element.imagePath, element.svgPath]
			: element.type === 'media'
				? [element.mediaPath, element.embeddedMediaPath, element.posterFramePath]
				: undefined,
		element.actionClick?.soundPath,
		element.actionHover?.soundPath,
	]);
}

// Each open ZIP has its own allocations. Keep just its most recent successful serialization.
const localSlides = new WeakMap<object, Map<string, LocalSlide>>();

// A room can still paste an element from a slide after a local save removed the slide.
// Retain only references to the base relationship entries. Read one only if it is needed.
const baseRelationships = new WeakMap<JSZip, Map<string, JSZip.JSZipObject>>();

const fromRoomTemplate = (element: PptxElement): boolean =>
	isTemplateElementId(element.id) && isReceived(element);

function copySlide(slide: PptxSlide): PptxSlide {
	// Inherited shapes are views onto a master/layout node. TemplateElementBaselineTracker
	// distinguishes stale copies by identity and must still see the original objects.
	const copy = withSlidePartOf(packageSaveCopy(slide), slide);
	for (const [i, element] of slide.elements.entries()) {
		if (isTemplateElementId(element.id)) copy.elements[i] = element;
	}
	// Layouts and masters are not shared: only this page's own copies are written into them. One
	// from the room would replace the shape for every slide.
	copy.elements = copy.elements.filter((element) => !fromRoomTemplate(element));
	// The slide writer only resolves a background by package path for room slides.
	return isSharedSlide(slide) ? shareModel(copy) : copy;
}

/**
 * Serializers adopt package paths, replace pending media with relationships and patch raw XML.
 * Doing that to room state makes those changes look like edits on the next Yjs reconciliation.
 * Take a private snapshot on submission, then apply this package's previous allocations only
 * once the save has the queue to itself. A peer always starts from the portable model.
 */
export class SharedPresentationSave {
	private readonly copies = new Map<string, ReadonlyMap<string, string>>();
	private readonly bindings = new Map<string, Map<string, Binding>>();
	private readonly allocations = new Map<
		PptxElement,
		{ slide: string; key: string; path: string }
	>();
	private readonly submitted: { id: string; fingerprint: string }[] = [];
	/** What of other people's content this file does not get (`shared-content-guard`). */
	leftOut: readonly LeftOutValue[] = [];
	/** What {@link complete} did. */
	parts: SharedParts | undefined;

	private constructor(
		private readonly zip: JSZip,
		readonly slides: PptxSlide[],
		private readonly origins: ValueOrigins | undefined,
	) {}

	static capture(zip: JSZip, slides: PptxSlide[]): SharedPresentationSave | undefined {
		if (!localSlides.has(zip) && !containsSharedModel(slides)) return undefined;
		return new SharedPresentationSave(zip, slides.map(copySlide), originsOf(slides));
	}

	/** The package was saved and opened again as `next`: its parts have the names they had. */
	static continueFrom(previous: JSZip, next: JSZip): void {
		const slides = localSlides.get(previous);
		if (slides) localSlides.set(next, slides);
		const relationships = baseRelationships.get(previous);
		if (relationships) baseRelationships.set(next, relationships);
		continueOwnFacts(previous, next);
	}

	/** The ids that the room has for the slides, once {@link prepare} gave them their parts. */
	get submittedIds(): string[] {
		return this.submitted.map(({ id }) => id);
	}

	/** Give the copies what this file lacks of the parts their elements name. */
	async complete(
		source: ElementCopySource | undefined,
		forEveryone: boolean,
		addLayout: AddLayout,
	): Promise<void> {
		const parts = await this.origins?.complete?.(this.slides, source, forEveryone, addLayout);
		if (!parts) return;
		this.parts = parts;
		for (const [slide, objects] of parts.notes) notesObjects.set(slide, objects);
	}

	/** Take content that would act out of the copies; the room and the editor keep it. */
	async guard(parse: (xml: string) => XmlObject): Promise<void> {
		// A slide not shared yet can hold a copy of someone else's shape; a known session tells.
		const slides = this.origins ? this.slides : this.slides.filter(isSharedSlide);
		this.leftOut = await guardSharedContent(this.zip, slides, parse, this.origins);
	}

	prepare(cachedXml: Map<string, XmlObject>): void {
		if (!baseRelationships.has(this.zip)) {
			const entries = new Map<string, JSZip.JSZipObject>();
			for (const id of cachedXml.keys()) {
				const entry = this.zip.file(relationshipsPartFor(id));
				if (entry) entries.set(id, entry);
			}
			baseRelationships.set(this.zip, entries);
		}
		const previous = localSlides.get(this.zip);
		if (!previous) {
			// The load cache can still reference the very same nodes as the room's rawXml.
			for (const [id, xml] of cachedXml) cachedXml.set(id, packageSaveCopy(xml));
		}
		const pass = new SlideFingerprintPass();
		for (const [index, slide] of this.slides.entries()) {
			const fingerprint = pass.hash(slide);
			this.submitted.push({ id: slide.id, fingerprint });
			const local = previous?.get(slide.id);
			if (!local || !cachedXml.has(local.saved.id)) continue;
			if (local.parts) this.copies.set(local.saved.id, local.parts);
			if (fingerprint === local.fingerprint && !slide.isDirty) {
				// Includes consumed animation sounds and newly allocated chart and media parts.
				this.slides[index] = copySlide(local.saved);
				if (local.bindings) this.bindings.set(local.saved.id, new Map(local.bindings));
				continue;
			}
			slide.id = local.saved.id;
			slide.rId = local.saved.rId;
			if (local.parts) remapPartPaths(slide, local.parts);
			if (local.bindings) this.restoreBindings(slide.id, slide.elements, local.bindings);
		}
		for (const slide of this.slides) {
			const source = slide.sourceSlideId && previous?.get(slide.sourceSlideId);
			if (source && cachedXml.has(source.saved.id)) slide.sourceSlideId = source.saved.id;
		}
	}

	get sourceRelationships(): ReadonlyMap<string, JSZip.JSZipObject> | undefined {
		return baseRelationships.get(this.zip);
	}

	recordBinding(slide: string, element: PptxElement, binding: Binding): void {
		const restored = this.allocations.get(element);
		if (restored && !binding.renames.size && !binding.copies.size) return;
		let bindings = this.bindings.get(slide);
		if (!bindings) this.bindings.set(slide, (bindings = new Map()));
		if (restored) {
			const previous = bindings.get(restored.key)!;
			const chain = (before: Map<string, string>, after: Map<string, string>) => {
				const result = new Map(after);
				for (const [from, to] of before) result.set(from, after.get(to) ?? to);
				return result;
			};
			bindings.set(restored.key, {
				...previous,
				renames: chain(previous.renames, binding.renames),
				copies: chain(previous.copies, binding.copies),
			});
			return;
		}
		const key = bindingKey(element);
		bindings.set(key, binding);
		const path = ownedPath(element, slide);
		if (path) this.allocations.set(element, { slide, key, path });
	}

	private restoreBindings(
		slide: string,
		elements: readonly PptxElement[],
		previous: ReadonlyMap<string, Binding>,
		envelopes: EnvelopeCopies = new Map(),
	): void {
		for (const element of elements) {
			if (isTemplateElementId(element.id)) continue;
			const binding = previous.get(bindingKey(element));
			if (binding) {
				this.recordBinding(slide, element, binding);
				if (
					binding.copies.size ||
					binding.renames.size ||
					binding.targets?.size ||
					element.relationshipSourcePath !== slide
				) {
					applyPartBinding(
						element,
						slide,
						element.relationshipSourcePath ?? slide,
						binding,
						envelopes,
					);
				}
			}
			if (element.type === 'group')
				this.restoreBindings(slide, element.children, previous, envelopes);
		}
	}

	recordDuplicate(parts: ReadonlyMap<string, string>): void {
		// clonePartGraph inserts the root before the parts reachable from it.
		const slide = parts.values().next().value;
		if (slide) this.copies.set(slide, parts);
	}

	commit(slides: readonly PptxSlide[]): void {
		// Chart family changes and Replace File can move an owned part after binding.
		for (const [element, original] of this.allocations) {
			const path = ownedPath(element, original.slide);
			const bindings = this.bindings.get(original.slide);
			const binding = bindings?.get(original.key);
			if (
				!path ||
				!bindings ||
				!binding ||
				path === (binding.copies.get(original.path) ?? original.path)
			)
				continue;
			const copies = new Map(binding.copies);
			copies.set(original.path, path);
			bindings.set(original.key, { ...binding, copies });
		}
		const next = new Map<string, LocalSlide>();
		for (const [index, saved] of slides.entries()) {
			const { id, fingerprint } = this.submitted[index]!;
			const parts = this.copies.get(saved.id);
			const bindings = this.bindings.get(saved.id);
			next.set(id, { fingerprint, saved, ...(parts && { parts }), ...(bindings && { bindings }) });
		}
		localSlides.set(this.zip, next);
		this.parts?.saved();
	}
}

function ownedPath(element: PptxElement, slide: string): string | undefined {
	if (element.type === 'chart') return element.chartData?.chartPartPath;
	if (element.type === 'ole' && !element.isLinked && element.oleTarget)
		return olePartPath(element.relationshipSourcePath ?? slide, element.oleTarget);
	return undefined;
}
