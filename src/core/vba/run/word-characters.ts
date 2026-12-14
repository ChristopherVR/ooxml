import { VbaHostError, type VbaHostObjects } from './host-objects';
import {
	officeCollectionClass,
	officeGetters,
	officeIndex,
	officeLong,
	officeReadClass,
} from './office';
import type { VbaWireObject, VbaWireValue } from './wire';
import type { Span, WordStory } from './word-story';
import type { wordPositions } from './word-units';

/** Characters return live ranges. Paragraphs include the complete paragraph
 * for partial selections. Materialize handles only when requested. */
export function wordCollections(
	objects: VbaHostObjects,
	story: WordStory,
	range: (start: number, end: number) => VbaWireObject,
	items: ReturnType<typeof wordPositions>['items'],
) {
	officeReadClass(objects, 'Paragraph', ['Range']);
	function collection(name: 'Characters' | 'Paragraphs') {
		officeCollectionClass(objects, name, [
			{ name: 'First', get: true },
			{ name: 'Last', get: true },
		]);
		const wrap = ({ start, end }: Span) => {
			if (name === 'Characters') return range(start, end);
			const span = story.track(start, end);
			return objects.add('Paragraph', {
				get: officeGetters({
					Range: () => {
						const live = span.read();
						return range(live.start, live.end);
					},
				}),
			});
		};
		return (bounds: () => Span) => {
			const current = () => items(name === 'Paragraphs', bounds());
			const at = (index: number) => wrap(current().at(index));
			return ([index]: readonly VbaWireValue[]) => {
				if (index && index.t !== 'missing') return at(officeIndex(index));
				return objects.add(name, {
					get: officeGetters({
						Count: () => officeLong(current().count),
						Item: ([i]) => at(officeIndex(i)),
						First: () => at(1),
						Last: () => {
							const list = current();
							return wrap(list.at(list.count));
						},
					}),
					enumerate: () => {
						const list = current();
						if (list.count > 4096) throw new VbaHostError(7);
						return Array.from({ length: list.count }, (_, i) => wrap(list.at(i + 1)));
					},
				});
			};
		};
	}
	const characters = collection('Characters');
	const paragraphs = collection('Paragraphs');
	return (bounds: () => Span) => ({
		Characters: characters(bounds),
		Paragraphs: paragraphs(bounds),
	});
}
