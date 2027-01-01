/**
 * A tab's edits to an opening presentation. Every original position must be accounted for once,
 * either in the order or in the list of explicit deletions. A slide that had not arrived is only
 * a reference into that original, never an empty slide to save. Changed slides use the editor's
 * portable JSON codec, including its binary fields. Only deck settings go in with them, even when
 * a binding hands us its whole state.
 */
import {
	buildPptxJsonDocument,
	parsePptxJsonDocument,
	pptxDataFromJsonDocument,
} from 'ooxml-core/pptx';
import type { PptxDeckOutline, PptxDeckSettings, PptxSlide } from 'ooxml-core/pptx';

import {
	isPendingSlide,
	pendingSlideIndex,
	pendingSlidesIntact,
} from '../render/controller/progressive-deck-controller';
import { partitionTemplateElements } from '../render/template-editing';
import type { IncompleteDeckCopy } from './incomplete-deck-copy';

interface Slot {
	/** Load position. A new slide has none. */
	index: number | null;
	/** Position of the edited slide in the accompanying JSON. */
	edit?: number;
	sectionId?: string | undefined;
	sectionName?: string | undefined;
}

interface Draft {
	source: string;
	positions: PptxDeckOutline['slides'];
	order: Slot[];
	removed: number[];
	changes: unknown;
}

function settingsOf(value: PptxDeckSettings): PptxDeckSettings {
	const {
		sections,
		customShows,
		presentationProperties,
		viewProperties,
		headerFooter,
		coreProperties,
		appProperties,
		customProperties,
		mruColors,
		presentationGuides,
	} = value;
	return {
		sections,
		customShows,
		presentationProperties,
		viewProperties,
		headerFooter,
		coreProperties,
		appProperties,
		customProperties,
		mruColors,
		presentationGuides,
	};
}

export interface ProgressiveSource {
	version: string;
	outline: PptxDeckOutline;
	width: number;
	height: number;
}

export function encodeEdits(
	source: ProgressiveSource,
	arrived: ReadonlyMap<number, PptxSlide>,
	copy: IncompleteDeckCopy,
): string | undefined {
	const { slides } = copy;
	if (!pendingSlidesIntact(slides) || !slides.length) return;
	const positions = new Map<string, number>();
	for (const [index, original] of arrived) positions.set(original.id, index);
	// On a second refresh an edit may already be on screen before the parser reaches it.
	const bySlideId = new Map(source.outline.slides.map(({ slideId }, index) => [slideId, index]));
	const edits: PptxSlide[] = [];
	const remaining = new Set(source.outline.slides.keys());
	const order: Slot[] = [];
	for (const current of slides) {
		const pending = pendingSlideIndex(current);
		const known = pending ?? positions.get(current.id);
		// Duplicate and Paste retain the package source for copying its parts. Their inherited
		// slide id and temporary relationship can both belong to originals. Like a new blank
		// slide, the copy gets its own package ids on save. Leave the live editor untouched.
		const slide =
			known === undefined && current.sourceSlideId && current.sourceSlideId !== current.id
				? { ...current, rId: '', slideId: undefined }
				: current;
		const index = known ?? bySlideId.get(slide.slideId ?? '') ?? null;
		const original = index === null ? undefined : arrived.get(index);
		if (index !== null) {
			const slot = source.outline.slides[index];
			if (
				!slot ||
				slot.rId !== slide.rId ||
				slot.slideId !== slide.slideId ||
				!remaining.delete(index)
			)
				return;
		}
		const { sectionId, sectionName } = slide;
		const slot: Slot = { index, sectionId, sectionName };
		if (pending === undefined && slide !== original) {
			slot.edit = edits.push(slide) - 1;
		}
		order.push(slot);
	}
	const changes = buildPptxJsonDocument(
		{ ...settingsOf(copy.settings), width: source.width, height: source.height, slides: edits },
		{ includeTimestamp: false },
	);
	const draft: Draft = {
		source: source.version,
		positions: source.outline.slides,
		order,
		removed: [...remaining],
		changes,
	};
	const encoded = JSON.stringify(draft);
	// Never replace a usable draft with one we cannot read back.
	return decodeEdits(source, encoded) ? encoded : undefined;
}

/** A malformed or mismatched draft never hides a slide of the original presentation. */
export function decodeEdits(source: ProgressiveSource, encoded: string) {
	try {
		const { positions, order, removed, changes, source: version } = JSON.parse(encoded) as Draft;
		if (
			source.version !== version ||
			!Array.isArray(order) ||
			!order.length ||
			!Array.isArray(removed)
		)
			return;
		if (
			!Array.isArray(positions) ||
			positions.length !== source.outline.slides.length ||
			source.outline.slides.some(
				({ rId, slideId }, i) => positions[i]?.rId !== rId || positions[i]?.slideId !== slideId,
			)
		)
			return;
		const document = parsePptxJsonDocument(changes);
		if (document.slides.some((slide) => !Array.isArray(slide.elements))) return;
		const data = pptxDataFromJsonDocument(document);
		if (data.width !== source.width || data.height !== source.height) return;
		const remaining = new Set(source.outline.slides.keys());
		for (const index of removed) if (!remaining.delete(index)) return;
		const ids = new Set<string>();
		let used = 0;
		for (const { index, edit, sectionId, sectionName } of order) {
			if (index !== null && !remaining.delete(index)) return;
			if (
				(sectionId !== undefined && typeof sectionId !== 'string') ||
				(sectionName !== undefined && typeof sectionName !== 'string')
			)
				return;
			if (edit === undefined) {
				if (index === null) return;
				continue;
			}
			const slide = data.slides[edit];
			if (
				edit !== used++ ||
				!slide ||
				typeof slide.id !== 'string' ||
				!slide.id ||
				isPendingSlide(slide) ||
				ids.has(slide.id)
			)
				return;
			ids.add(slide.id);
			if (index !== null) {
				const slot = source.outline.slides[index];
				if (!slot || slot.rId !== slide.rId || slot.slideId !== slide.slideId) return;
			} else if (
				positions.some(({ slideId, rId }) => slideId === slide.slideId || rId === slide.rId)
			)
				return;
		}
		if (remaining.size || used !== data.slides.length) return;
		const split = partitionTemplateElements(data.slides);
		return {
			settings: { ...source.outline.settings, ...settingsOf(data) },
			templates: split.templateElementsBySlideId,
			apply(placeholders: readonly PptxSlide[]) {
				return order.map(({ index, edit, sectionId, sectionName }, i) => {
					const slide = edit === undefined ? placeholders[index!]! : split.slides[edit]!;
					return { ...slide, slideNumber: i + 1, sectionId, sectionName };
				});
			},
		};
	} catch {
		return;
	}
}

/**
 * Not every binding calls a change of these an edit. The view toggles are none anywhere, and some
 * bindings write the seeded recent colours straight back.
 */
export function sameSettings(a: PptxDeckSettings, b: PptxDeckSettings): boolean {
	const text = (settings: PptxDeckSettings) =>
		JSON.stringify([
			settings.sections ?? [],
			settings.customShows ?? [],
			{ ...settings.presentationProperties, mruColors: undefined },
			settings.coreProperties ?? {},
			settings.appProperties ?? {},
			settings.customProperties ?? [],
		]);
	return text(a) === text(b);
}
