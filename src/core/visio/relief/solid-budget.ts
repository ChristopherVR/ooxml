import type { VisioPage, VisioShape } from '../model';
import type { SolidBudget } from './solid-parts';

/** The solids of shapes at most: an arrowhead is one of its own. */
const countSolids = (shapes: readonly VisioShape[]): number =>
	shapes.reduce(
		(sum, { style: { bevel, startArrow, endArrow, fill, linePattern }, image, children }) => {
			const frame = image && (fill !== 'none' || linePattern);
			const own = bevel ? 1 + Number(!!startArrow) + Number(!!endArrow) + Number(!!frame) : 0;
			return sum + own + countSolids(children);
		},
		0,
	);

/** The points worked out for the bevels of a page, four to a pixel: some seconds the first time. */
const MAX_PLACES = 16_000_000;
/** The bevels of a page: a third of a millisecond each the first time, and a tenth of that again. */
const MAX_SOLIDS = 8_000;
/** What the solids of the pages drawn together may cost. */
export const solidBudget = (pages: readonly VisioPage[]): SolidBudget => ({
	pictures: { bytes: 16 * 1024 * 1024, pixels: 4_000_000, read: new Map() },
	solids: MAX_SOLIDS,
	places: MAX_PLACES,
	// The same share for all, so that a page looks the same whatever was drawn before.
	each:
		MAX_PLACES /
		Math.min(
			MAX_SOLIDS,
			Math.max(
				12,
				pages.reduce((sum, page) => sum + countSolids(page.shapes), 0),
			),
		),
	visits: 4 * MAX_PLACES,
	// Fewer than the other nodes of a page.
	paths: 50_000,
	walls: { pairs: 250_000_000 },
});

/** What to say about the solids that were too much for a budget. */
export const solidNotices = ({ short, shortPaths, walls, flatPicture }: SolidBudget): string[] => [
	...(flatPicture ? ['Some pictures are shown without their beveled edges.'] : []),
	...(shortPaths
		? [
				'The depth or contour of some 3-D shapes was omitted because it exceeds the safe drawing limit.',
			]
		: []),
	...(short
		? ['The bevel of some 3-D shapes was omitted because it exceeds the safe drawing limit.']
		: []),
	...(walls.short
		? [
				'The inner walls of holes in some 3-D shapes may be missing because they exceed the safe drawing limit.',
			]
		: []),
];
