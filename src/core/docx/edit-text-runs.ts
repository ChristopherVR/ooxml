import { diffText } from '../text/text-diff';

/** Apply changes from right to left so offsets refer to the original runs.
 * A replacement at a style boundary inherits the first replaced character.
 * A pure insertion takes the preceding run, as when typing at its end. */
export function editedTextRuns(before: readonly string[], text: string): string[] {
	const values = [...before];
	const old = before.join('');
	for (const change of diffText(old, text).reverse()) {
		let offset = 0;
		let inserted = false;
		for (let index = 0; index < before.length; index++) {
			const value = values[index]!;
			const length = before[index]!.length;
			const end = offset + length;
			if (offset > change.fromEnd) break;
			if (
				end > change.fromStart ||
				(end === change.fromStart && change.fromStart === change.fromEnd)
			) {
				const from = Math.max(0, change.fromStart - offset);
				const to = Math.min(length, change.fromEnd - offset);
				const replacement = inserted ? '' : text.slice(change.toStart, change.toEnd);
				values[index] = value.slice(0, from) + replacement + value.slice(Math.max(from, to));
				inserted = true;
			}
			offset = end;
		}
	}
	return values;
}
