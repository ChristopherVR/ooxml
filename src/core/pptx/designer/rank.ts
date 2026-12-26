/**
 * The order ideas are offered in. The best of each kind comes first, then the second best, so the
 * first few look different from each other. The order is the same every time for the same slide.
 *
 * @module pptx/designer/rank
 */
import type { BuiltDesign } from './build';
import type { SlideFacts } from './facts';
import type { DesignFamily, DesignIdea } from './types';

/** What an idea of each kind starts from: how much it does for a slide it suits. */
const BASE: Record<DesignFamily, number> = {
	timeline: 1,
	process: 1,
	pictureFull: 0.95,
	pictureHalf: 0.9,
	listSmartArt: 0.85,
	titlePanel: 0.8,
	pictureGrid: 0.75,
	pictureStrip: 0.75,
	titleBand: 0.75,
	listColumns: 0.65,
	accentLine: 0.6,
	provider: 0.9,
};

/** Share of the slide that is covered, and how far its middle lies from the slide's. */
function balance(design: BuiltDesign, { input }: SlideFacts): number {
	let area = 0;
	let middleX = 0;
	let middleY = 0;
	for (const { x, y, width, height } of [...design.plan.place, ...(design.plan.decorate ?? [])]) {
		const own = width * height;
		area += own;
		middleX += own * (x + width / 2);
		middleY += own * (y + height / 2);
	}
	if (area === 0) return 0;
	const offX = Math.abs(middleX / area / input.width - 0.5);
	const offY = Math.abs(middleY / area / input.height - 0.5);
	return 1 - Math.min(1, offX + offY);
}

/** How far the content moves, as a share of the slide; a smaller change reads as the same slide. */
function movement(design: BuiltDesign, { input, elements }: SlideFacts): number {
	const before = new Map(elements.map((element) => [element.id, element]));
	const moves = design.plan.place.map((box) => {
		const from = before.get(box.elementId);
		if (!from) return 0;
		const x = (box.x + box.width / 2 - from.x - from.width / 2) / input.width;
		const y = (box.y + box.height / 2 - from.y - from.height / 2) / input.height;
		return Math.min(1, Math.hypot(x, y));
	});
	return moves.length > 0 ? moves.reduce((sum, move) => sum + move, 0) / moves.length : 0;
}

function score(design: BuiltDesign, facts: SlideFacts): number {
	const value =
		BASE[design.plan.family] -
		(1 - design.textScale) * 0.6 -
		design.cropLoss * 0.5 +
		balance(design, facts) * 0.15 -
		movement(design, facts) * 0.1;
	return Math.round(value * 10_000) / 10_000;
}

/** The ideas in the order the pane shows them: at most `perFamily` of a kind and `limit` in all. */
export function rankDesigns(
	designs: readonly BuiltDesign[],
	facts: SlideFacts,
	{ limit, perFamily }: { limit: number; perFamily: number },
): DesignIdea[] {
	const ideas = designs.map((design): DesignIdea => ({
		id: `${design.plan.family}:${design.plan.variant}`,
		family: design.plan.family,
		elements: design.elements,
		...(design.plan.smartArt && { smartArt: { ...design.plan.smartArt } }),
		addedIds: design.addedIds,
		score: score(design, facts),
	}));
	ideas.sort((a, b) => b.score - a.score || (a.id < b.id ? -1 : 1));
	const counts = new Map<DesignFamily, number>();
	const rounds = ideas.map((idea) => {
		const round = counts.get(idea.family) ?? 0;
		counts.set(idea.family, round + 1);
		return { idea, round };
	});
	return rounds
		.filter(({ round }) => round < perFamily)
		.sort((a, b) => a.round - b.round)
		.slice(0, limit)
		.map(({ idea }) => idea);
}
