import { VbaHostError, type VbaHostObjects } from './host-objects';
import { officeGetters, officeIndex, officeLong } from './office';
import type { VbaWireObject, VbaWireValue } from './wire';
import type { Span } from './word-story';

/** Each item is itself a live Range. Avoid creating one handle per character
 * when a macro only asks for Count or indexes into a large document. */
export function wordCharacters(
	objects: VbaHostObjects,
	range: (start: number, end: number) => VbaWireObject,
) {
	objects.defineClass({
		name: 'Characters',
		defaultMember: 'Item',
		enumerable: true,
		members: [
			{ name: 'Item', get: true, params: ['Index'], required: 1 },
			...['First', 'Last', 'Count'].map((name) => ({ name, get: true })),
		],
	});
	return (bounds: () => Span) => {
		const count = () => {
			const { start, end } = bounds();
			return end - start;
		};
		const at = (n: number) => {
			const { start, end } = bounds();
			if (n < 1 || start + n > end) throw new VbaHostError(5941);
			return range(start + n - 1, start + n);
		};
		return ([index]: readonly VbaWireValue[]) => {
			if (index && index.t !== 'missing') return at(officeIndex(index));
			return objects.add('Characters', {
				get: officeGetters({
					Count: () => officeLong(count()),
					Item: ([i]) => at(officeIndex(i)),
					First: () => at(1),
					Last: () => at(count()),
				}),
				enumerate: () => {
					const length = count();
					if (length > 4096) throw new VbaHostError(7);
					return Array.from({ length }, (_, i) => at(i + 1));
				},
			});
		};
	};
}
