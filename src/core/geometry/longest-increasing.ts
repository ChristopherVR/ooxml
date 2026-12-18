/**
 * Indices of a longest strictly increasing run of `values`: the items of a reordered list that
 * kept their relative order, so every other item moved. Negative values never join it.
 */
export function longestIncreasing(values: readonly number[]): Set<number> {
	// tails[k]: index of the smallest value ending an increasing run of length k + 1.
	const tails: number[] = [];
	const previous = new Array<number>(values.length).fill(-1);
	values.forEach((value, index) => {
		if (value < 0) return;
		let low = 0;
		let high = tails.length;
		while (low < high) {
			const middle = (low + high) >> 1;
			if (values[tails[middle]!]! < value) low = middle + 1;
			else high = middle;
		}
		previous[index] = low > 0 ? tails[low - 1]! : -1;
		tails[low] = index;
	});
	const stays = new Set<number>();
	for (let index = tails.at(-1) ?? -1; index >= 0; index = previous[index]!) stays.add(index);
	return stays;
}
