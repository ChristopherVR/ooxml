/**
 * Paragraph steps of each animated shape's text, for the timing writer.
 *
 * @module services/animation-paragraph-ranges
 */
import type { PptxElement, PptxElementAnimation } from '../types';
import { hasTextProperties } from '../types/type-guards';
import { flattenElementsDeep } from '../utils/flatten-elements';
import {
	type ParagraphRange,
	paragraphBuildRanges,
	type ParagraphRangesByShape,
} from './animation-write-paragraph-build';

/**
 * Map each written animation's `elementId` to its shape's paragraph steps.
 *
 * `sourceAnimations` name shapes by element id and `writtenAnimations` are the
 * same list remapped to the shape ids the timing tree uses, index for index.
 * Only by-paragraph builds are looked up.
 */
export function paragraphRangesForAnimations(
	elements: readonly PptxElement[],
	sourceAnimations: readonly PptxElementAnimation[],
	writtenAnimations: readonly PptxElementAnimation[],
): ParagraphRangesByShape {
	const byId = new Map(flattenElementsDeep(elements).map((element) => [element.id, element]));
	const ranges = new Map<string, readonly ParagraphRange[]>();
	sourceAnimations.forEach((source, index) => {
		const written = writtenAnimations[index];
		if (!written || source.sequence !== 'byParagraph') {
			return;
		}
		const element = byId.get(source.elementId);
		if (!element || !hasTextProperties(element) || !element.textSegments) {
			return;
		}
		ranges.set(written.elementId, paragraphBuildRanges(element.textSegments));
	});
	return ranges;
}
