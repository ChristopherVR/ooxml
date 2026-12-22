import { diffText, type TextChange } from '../text/text-diff';

/** The run outside a link for text inserted at the link's edge, if the insertion is there. */
function runBesideLink(
	before: readonly string[],
	links: readonly unknown[],
	change: TextChange,
): number | undefined {
	const at = change.fromStart;
	if (at !== change.fromEnd) return undefined;
	const touching: number[] = [];
	let offset = 0;
	for (const [index, value] of before.entries()) {
		if (offset > at) break;
		const end = offset + value.length;
		if (offset < at && at < end) return undefined;
		if (end >= at) touching.push(index);
		offset = end;
	}
	const [first] = touching;
	if (first === undefined || !links[first]) return undefined;
	// Between two runs of one link the text is in it.
	if (touching.some((index) => index !== first && links[index] === links[first])) return undefined;
	return touching.find((index) => !links[index]);
}

/** Apply changes from right to left so offsets refer to the original runs.
 * A replacement at a style boundary inherits the first replaced character.
 * A pure insertion takes the preceding run, as when typing at its end. With `links`, the link each
 * run is in, one at the edge of a link takes a run outside it where there is one. */
export function editedTextRuns(
	before: readonly string[],
	text: string,
	links?: readonly unknown[],
): string[] {
	const values = [...before];
	const old = before.join('');
	for (const change of diffText(old, text).reverse()) {
		const beside = links && runBesideLink(before, links, change);
		if (beside !== undefined) {
			const offset = before.slice(0, beside).join('').length;
			const at = change.fromStart - offset;
			const value = values[beside]!;
			values[beside] =
				value.slice(0, at) + text.slice(change.toStart, change.toEnd) + value.slice(at);
			continue;
		}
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
