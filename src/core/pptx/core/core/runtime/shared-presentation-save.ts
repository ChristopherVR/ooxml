import type { PptxElement, PptxSlide, XmlObject } from '../../types';
import { isTemplateElementId } from '../../utils/group-ops';
import { containsSharedModel } from '../../utils/shared-model';
import { remapPartPaths } from '../builders/duplicate-slide-parts';
import { applyPartBinding, type Binding } from './element-part-binding';
import { elementRelationshipIds, type EnvelopeCopies } from './element-relationship-ids';
import { packageSaveCopy } from './package-save-copy';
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

function copySlide(slide: PptxSlide): PptxSlide {
	// Inherited shapes are views onto a master/layout node. TemplateElementBaselineTracker
	// distinguishes stale copies by identity and must still see the original objects.
	const copy = packageSaveCopy(slide);
	for (const [i, element] of slide.elements.entries()) {
		if (isTemplateElementId(element.id)) copy.elements[i] = element;
	}
	return copy;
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
	private readonly charts = new Map<PptxElement, { slide: string; key: string; path: string }>();
	private readonly submitted: { id: string; fingerprint: string }[] = [];

	private constructor(
		private readonly zip: object,
		readonly slides: PptxSlide[],
	) {}

	static capture(zip: object, slides: PptxSlide[]): SharedPresentationSave | undefined {
		if (!localSlides.has(zip) && !containsSharedModel(slides)) return undefined;
		return new SharedPresentationSave(zip, slides.map(copySlide));
	}

	prepare(cachedXml: Map<string, XmlObject>): void {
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

	recordBinding(slide: string, element: PptxElement, binding: Binding): void {
		const restored = this.charts.get(element);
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
		if (element.type === 'chart' && element.chartData?.chartPartPath) {
			this.charts.set(element, { slide, key, path: element.chartData.chartPartPath });
		}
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
		// A chart family switch happens after binding and reallocates the part while
		// retaining its relationship. Carry that last allocation into the next edit.
		for (const [element, original] of this.charts) {
			if (element.type !== 'chart') continue;
			const path = element.chartData?.chartPartPath;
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
	}
}
