/**
 * collaboration-parts-warnings.ts: what the slides of a room say about objects whose parts did not
 * arrive (`collaboration-parts.ts`).
 */
import { elementName } from '../../core/carried/element-name';
import type { RoomParts } from './collaboration-parts';

export type MissingPart = 'missing' | 'withheld';
/** By slide and element. */
export type MissingParts = ReadonlyMap<string, ReadonlyMap<string, MissingPart>>;

export const missingWarnings =
	(missing: MissingParts, elementsOf: RoomParts['elementsOf']): RoomParts['warningsFor'] =>
	(slide, index) => {
		const names = new Map(elementsOf(slide).map((element) => [element.id, elementName(element)]));
		return [...(missing.get(slide.id) ?? [])]
			.filter(([elementId]) => names.has(elementId) || elementId === slide.id)
			.map(([elementId, reason]) => ({
				message: `The original data of the object is ${reason}.`,
				severity: 'warning',
				scope: 'element',
				slideId: slide.id,
				elementId,
				place: {
					slide: index + 1,
					// A sound is told of under the slide itself.
					...(names.has(elementId) ? { name: names.get(elementId) } : { isSound: true }),
					...(reason === 'withheld' && { tooLarge: true }),
				},
			}));
	};
