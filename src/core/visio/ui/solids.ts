import type { VisioDocument, VisioPage, VisioShape } from '../model';
import { loadOnDemand } from '../load-on-demand';
import type { SolidRender } from '../scene-3d';
import type { ConvergingCell, SolidBudget, SolidParts } from '../relief';
import type { LaidPaint } from '../pattern-in-3d';
import type { VisioBox } from './path-box';

export type { SolidBudget, SolidLayer, SolidParts, SolidPath } from '../relief';

type Draw = Pick<
	typeof import('../on-demand'),
	'convergingCells' | 'layPattern' | 'singleEdges' | 'solidParts'
>;
let draw: Draw | undefined;
/** Loads what works out bevels, lights, depths and glows, which few drawings have. */
export const loadVisioSolids = async (): Promise<void> => {
	draw ??= await loadOnDemand();
};
export const visioSolidsReady = (): boolean => draw !== undefined;

const isSolid = ({ style: { bevel } }: VisioShape): boolean => !!bevel;
const countSolids = (shapes: readonly VisioShape[]): number =>
	shapes.reduce((sum, shape) => sum + Number(isSolid(shape)) + countSolids(shape.children), 0);
const needsSolids = (shape: VisioShape): boolean =>
	isSolid(shape) ||
	!!shape.style.rotation3d ||
	!!shape.style.glow ||
	shape.children.some(needsSolids);
/** Whether any page has a shape that needs `loadVisioSolids`. */
export const hasVisioSolids = (document: VisioDocument): boolean =>
	document.pages.some((page) => page.shapes.some(needsSolids));

/** Where the paints of a pattern lie in 3-D (`layPattern`). */
export const visioPatternIn3d = (
	...args: Parameters<Draw['layPattern']>
): LaidPaint[] | undefined => draw?.layPattern(...args);
/** The edges of a fill that glow (`singleEdges`): undefined for all of them, or before they load. */
export const visioSingleEdges = (path: string): string | undefined => draw?.singleEdges(path);

/** The points worked out for the bevels of a page, four to a pixel: some seconds the first time. */
const MAX_PLACES = 16_000_000;
/** What the solids of the pages drawn together may cost. */
export const visioSolidBudget = (pages: readonly VisioPage[]): SolidBudget => ({
	places: MAX_PLACES,
	// Bevels of a turned shape take twice as many as they have, and none more than a share of it.
	each:
		MAX_PLACES / Math.max(24, 2 * pages.reduce((sum, page) => sum + countSolids(page.shapes), 0)),
	visits: 4 * MAX_PLACES,
	// Fewer than the other nodes of a page.
	paths: 50_000,
	walls: { pairs: 250_000_000 },
});
/** The parts of a shape in 3-D (`solidParts`); undefined for a flat one, or before they load. */
export function visioSolidParts(
	shape: VisioShape,
	solid: SolidRender | undefined,
	unit: number,
	budget: SolidBudget,
): SolidParts | undefined {
	return isSolid(shape) || solid?.projection.perspective
		? draw?.solidParts(shape, solid, unit, budget)
		: undefined;
}
/** How text and pictures in `box` converge with a perspective (`convergingCells`). */
export const visioConvergence = (
	{ projection, unit }: SolidRender,
	box: VisioBox,
	lap: boolean,
): ConvergingCell[] | undefined => draw?.convergingCells(projection, box, unit, lap);
