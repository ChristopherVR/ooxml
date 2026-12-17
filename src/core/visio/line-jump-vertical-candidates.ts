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

function firstMatching(length: number, matches: (index: number) => boolean): number {
	let lo = 0;
	let hi = length;
	while (lo < hi) {
		const mid = (lo + hi) >>> 1;
		if (matches(mid)) hi = mid;
		else lo = mid + 1;
	}
	return lo;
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
			const prefixMaxY = new Float64Array(segments.length);
			let maxY = -Infinity;
			for (let i = 0; i < segments.length; i++) {
				maxY = Math.max(maxY, segments[i]!.maxY);
				prefixMaxY[i] = maxY;
			}
			this.byY = { segments, prefixMaxY };
		}
		const { segments, prefixMaxY } = this.byY;
		// Individual maxY values are not sorted: a long earlier connector may still span the query.
		const yStart = firstMatching(segments.length, (i) => prefixMaxY[i]! >= query.minY);
		const yEnd = firstMatching(segments.length, (i) => segments[i]!.minY > query.maxY);
		return yEnd - yStart < end - start ? { segments, start: yStart, end: yEnd } : xWindow;
	}
}
