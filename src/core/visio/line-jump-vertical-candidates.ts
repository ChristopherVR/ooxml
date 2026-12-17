interface Bounds {
	minX: number;
	maxX: number;
	minY: number;
	maxY: number;
}

interface VerticalSegment {
	ax: number;
	minY: number;
	maxY: number;
}

// Two more binary searches can cost about as much as scanning a short X window.
const SHORT_WINDOW = 32;

export function firstMatching(length: number, matches: (index: number) => boolean): number {
	let lo = 0;
	let hi = length;
	while (lo < hi) {
		const mid = (lo + hi) >>> 1;
		if (matches(mid)) hi = mid;
		else lo = mid + 1;
	}
	return lo;
}

/** Highest bound reached at or before each position in the sorted list. */
export function prefixMaximum<T>(items: readonly T[], bound: (item: T) => number): Float64Array {
	const result = new Float64Array(items.length);
	let high = -Infinity;
	for (let i = 0; i < items.length; i++) {
		const limit = bound(items[i]!);
		if (limit > high) high = limit;
		result[i] = high;
	}
	return result;
}

/** For a large set of verticals sharing X coordinates, trim with the Y range instead. */
export class VerticalJumpCandidates<T extends VerticalSegment> {
	private byY?: { segments: T[]; prefixMaxY: Float64Array };

	constructor(private readonly byX: readonly T[]) {}

	window(query: Bounds): { segments: readonly T[]; start: number; end: number } {
		const byX = this.byX;
		const start = firstMatching(byX.length, (i) => !(byX[i]!.ax < query.minX));
		const end = firstMatching(byX.length, (i) => !(byX[i]!.ax <= query.maxX));
		const xWindow = { segments: byX, start, end };
		if (end - start <= SHORT_WINDOW || !(query.minY <= query.maxY)) return xWindow;

		if (!this.byY) {
			const segments = [...byX].sort((a, b) => a.minY - b.minY);
			const prefixMaxY = prefixMaximum(segments, (s) => s.maxY);
			this.byY = { segments, prefixMaxY };
		}
		const { segments, prefixMaxY } = this.byY;
		// Individual maxY values are not sorted: a long earlier connector may still span the query.
		const yStart = firstMatching(segments.length, (i) => prefixMaxY[i]! >= query.minY);
		const yEnd = firstMatching(segments.length, (i) => segments[i]!.minY > query.maxY);
		return yEnd - yStart < end - start ? { segments, start: yStart, end: yEnd } : xWindow;
	}
}
