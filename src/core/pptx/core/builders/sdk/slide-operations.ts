/**
 * Slide cloning operations for the headless PPTX SDK.
 *
 * Provides deep-clone functionality that creates fully independent
 * slide copies with new element IDs so they can safely coexist
 * in the same presentation.
 *
 * @module sdk/slide-operations
 */

import type { PptxElement } from '../../types/elements';
import type { PptxSlide } from '../../types/presentation';
import {
	cloneSlide as cloneSlideDeep,
	cloneElement as cloneElementDeep,
} from '../../utils/clone-utils';
import { renewCopiedElementIds, renewCopiedSlideIds } from '../../utils/copied-element-ids';

// ---------------------------------------------------------------------------
// ID re-assignment helpers
// ---------------------------------------------------------------------------

let cloneIdCounter = 0;

function generateCloneId(prefix: string): string {
	cloneIdCounter += 1;
	return `${prefix}_clone_${Date.now().toString(36)}_${cloneIdCounter}`;
}

/** Reset the clone ID counter (useful for tests). */
export function resetCloneIdCounter(): void {
	cloneIdCounter = 0;
}

const CLONE_ID_PREFIXES: Partial<Record<PptxElement['type'], string>> = {
	text: 'txt',
	shape: 'shp',
	connector: 'cxn',
	image: 'img',
	picture: 'img',
	table: 'tbl',
	chart: 'cht',
	media: 'med',
	group: 'grp',
};

const cloneIdFor = (element: PptxElement): string =>
	generateCloneId(CLONE_ID_PREFIXES[element.type] ?? element.type);

// ---------------------------------------------------------------------------
// Public API
// ---------------------------------------------------------------------------

/**
 * Deep-clone a slide, assigning new unique IDs to the clone and all
 * its elements (including nested group children).
 *
 * Uses the existing `cloneSlide` from clone-utils for deep copying,
 * then re-assigns IDs so the cloned slide is fully independent.
 *
 * @param slide - The source slide to clone.
 * @param newSlideNumber - The 1-based slide number for the clone.
 * @returns A fully independent copy with new IDs.
 *
 * @example
 * ```ts
 * const cloned = duplicateSlide(data.slides[0], data.slides.length + 1);
 * data.slides.push(cloned);
 * ```
 */
export function duplicateSlide(slide: PptxSlide, newSlideNumber: number): PptxSlide {
	// Deep-clone the slide to break all shared references
	const cloned = cloneSlideDeep(slide);

	// Retain the package source before changing identity. Pending copies can
	// still point to the original source; saved copies own their new parts.
	cloned.sourceSlideId = slide.id.startsWith('ppt/slides/')
		? slide.id
		: (slide.sourceSlideId ?? slide.id);

	// Assign new slide identity
	cloned.id = `slide${newSlideNumber}`;
	cloned.rId = `rId${newSlideNumber + 1}`;
	cloned.slideNumber = newSlideNumber;

	// Re-assign IDs to all elements so they don't collide; effects and connectors follow.
	renewCopiedSlideIds(cloned, cloneIdFor);

	return cloned;
}

/**
 * Deep-clone a single element with a new unique ID.
 *
 * For group elements, all children are recursively cloned and
 * receive new IDs as well.
 *
 * @param element - The element to clone.
 * @returns A fully independent copy with a new ID.
 */
export function duplicateElement(element: PptxElement): PptxElement {
	const cloned = cloneElementDeep(element);
	renewCopiedElementIds([cloned], cloneIdFor);
	return cloned;
}
