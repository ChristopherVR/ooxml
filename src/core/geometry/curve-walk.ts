import { distanceBetween, partOf, pointOn, type CurvePiece } from './curve-piece';
import type { Point2 } from './svg-path-types';

/** A stretch of outline between two places where outlines meet. */
export interface Edge {
	piece: CurvePiece;
	start: number;
	end: number;
	/** For each shape that has it, how often its area ends here. */
	owners: Map<number, number>;
}
/** An edge as it is walked; for the faces, `of` is the edge it runs back along. */
export interface Half {
	edge: Edge;
	of?: Edge;
}
export const toPiece = ({ edge }: Half) => edge.piece;
export const backwards = (edge: Edge): Edge => ({
	piece: partOf(edge.piece, 1, 0),
	start: edge.end,
	end: edge.start,
	owners: edge.owners,
});

/** Follow the edges round the area at their left. Outlines that only touch stay apart. */
export function walkEdges(
	halves: readonly Half[],
	nodes: readonly Point2[],
	spend: () => void,
): Half[][] {
	const at = new Map<number, Half[]>();
	for (const half of halves) {
		const list = at.get(half.edge.start);
		if (list) list.push(half);
		else at.set(half.edge.start, [half]);
	}
	const next = new Map<Half, Half>();
	const arriving = new Map<number, Half[]>();
	for (const half of halves) {
		const list = arriving.get(half.edge.end);
		if (list) list.push(half);
		else arriving.set(half.edge.end, [half]);
	}
	for (const [node, incoming] of arriving) {
		const leaving = at.get(node) ?? [];
		const center = nodes[node]!;
		// The way each edge leaves the node, seen on one small circle, tells curves that touch apart.
		const reach = Math.min(
			0.05,
			...[...incoming, ...leaving].map(
				({ edge }) => distanceBetween(pointOn(edge.piece, 0.5), center) / 4,
			),
		);
		const way = (half: Half, back: boolean) => {
			spend();
			let low = 0,
				high = 0.5;
			for (let step = 0; step < 40; step++) {
				const middle = (low + high) / 2;
				const p = pointOn(half.edge.piece, back ? 1 - middle : middle);
				if (distanceBetween(p, center) < reach) low = middle;
				else high = middle;
			}
			const p = pointOn(half.edge.piece, back ? 1 - high : high);
			return Math.atan2(p.y - center.y, p.x - center.x);
		};
		const fan = [
			...leaving.map((half) => ({ half, angle: way(half, false), out: true })),
			...incoming.map((half) => ({ half, angle: way(half, true), out: false })),
		];
		// Clockwise. The area to the left of an edge that arrives ends at the next one that leaves; an
		// edge and its way back share an angle, and the way back is not the next.
		fan.sort((a, b) => {
			const turn = b.angle - a.angle;
			return Math.abs(turn) > 1e-9 ? turn : Number(b.out) - Number(a.out);
		});
		const taken = new Set<Half>();
		for (let i = 0; i < fan.length; i++) {
			if (fan[i]!.out) continue;
			for (let j = i + 1; j < i + fan.length; j++) {
				spend();
				const { half, out } = fan[j % fan.length]!;
				if (!out || taken.has(half)) continue;
				taken.add(half);
				next.set(fan[i]!.half, half);
				break;
			}
		}
	}
	const result: Half[][] = [];
	const used = new Set<Half>();
	for (const seed of halves) {
		if (used.has(seed)) continue;
		const loop: Half[] = [];
		let half: Half | undefined = seed;
		while (half && !used.has(half)) {
			spend();
			used.add(half);
			loop.push(half);
			half = next.get(half);
		}
		if (half === seed) result.push(loop);
	}
	return result;
}
