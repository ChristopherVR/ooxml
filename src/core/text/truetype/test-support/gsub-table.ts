/** Test fixture: a small table of glyph substitutions. */
const be16 = (...values: number[]) => values.flatMap((value) => [(value >> 8) & 255, value & 255]);
const tag = (name: string) => [...name].map((char) => char.charCodeAt(0));

/** A GSUB table with one script, whose `features` each have one lookup: [tag, type, subtable]. */
export function gsub(script: string, features: readonly [string, 1 | 4, number[]][]): Uint8Array {
	const count = features.length;
	const scripts = [
		...be16(1),
		...tag(script),
		...be16(8),
		...be16(4, 0),
		...be16(0, 0xffff, count, ...features.keys()),
	];
	const featureList = [
		...be16(count),
		...features.flatMap(([name], index) => [...tag(name), ...be16(2 + count * 6 + index * 6)]),
		...features.flatMap((_, index) => be16(0, 1, index)),
	];
	const lookups: number[] = [];
	const offsets: number[] = [];
	for (const [, type, subtable] of features) {
		offsets.push(2 + count * 2 + lookups.length);
		lookups.push(...be16(type, 0, 1, 8), ...subtable);
	}
	const lookupList = [...be16(count, ...offsets), ...lookups];
	return Uint8Array.from([
		...be16(1, 0, 10, 10 + scripts.length, 10 + scripts.length + featureList.length),
		...scripts,
		...featureList,
		...lookupList,
	]);
}

/** Replace `from` with `to`: single substitution, format 2. */
export const single = (from: number, to: number) => be16(2, 8, 1, to, 1, 1, from);
/** `first` followed by `second` becomes `ligature`. */
export const ligature = (first: number, second: number, glyph: number) =>
	be16(1, 18, 1, 8, 1, 4, glyph, 2, second, 1, 1, first);
