import type { VisioDocument, VisioPage, VisioShape } from '../model';
import { loadOnDemand } from '../load-on-demand';
import type { Scene, SolidRender } from '../scene-3d';
import type { ConvergingCell, SolidBudget, SolidParts } from '../relief';
import type { VisioBox } from './path-box';

export type { SolidBudget, SolidLayer, SolidParts, SolidPath } from '../relief';

type Draw = Pick<
	typeof import('../on-demand'),
	| 'glowLines'
	| 'convergingCells'
	| 'dashedLine'
	| 'glowPlane'
	| 'layPattern'
	| 'sceneCentre'
	| 'sceneMembers'
	| 'sceneOrder'
	| 'singleEdges'
	| 'solidBudget'
	| 'loadSolidPictureDecoder'
	| 'solidPictureDecoder'
	| 'solidNotices'
	| 'solidParts'
>;
let draw: Draw | undefined;
/** Loads what works out bevels, lights, depths and glows, which few drawings have. */
export const loadVisioSolids = async (): Promise<void> => {
	draw ??= await loadOnDemand();
};
/** What `loadVisioSolids` has loaded; undefined before. */
export const visioSolids = (): Draw | undefined => draw;

/** The order to draw a group's members in: as saved, or far to near among solids in a scene. */
export const drawingOrder = (
	{ children }: VisioShape,
	scene: Scene | undefined,
): readonly VisioShape[] =>
	(scene && draw?.sceneOrder(children, scene.projection, scene.unit)) || children;
/** Draw the visible parts of a group's solids on each side of the faces that cover them. */
export function drawSceneMembers(
	{ children }: VisioShape,
	scene: Scene | undefined,
	visible: WeakMap<VisioShape, boolean> | undefined,
	paint: (shape: VisioShape, view: Scene | undefined) => void,
	paintBehind: (shape: VisioShape, view: Scene) => boolean,
) {
	const members = scene && draw?.sceneMembers(children, scene.projection, scene.unit, visible);
	let insert: { shape: VisioShape; level: number } | undefined;
	for (const member of members?.order ?? children) {
		// Draw the full body behind the panel. Clip the front only if that first paint succeeded.
		const below = members?.behind.get(member);
		if (
			below &&
			scene &&
			scene.floor === undefined &&
			paintBehind(below.shape, { ...scene, split: true })
		)
			insert = below;
		if (insert?.shape === member && scene) {
			paint(member, { ...scene, floor: insert.level, split: true });
			insert = undefined;
			continue;
		}
		const floor = members?.floors.get(member);
		paint(
			member,
			scene && floor !== undefined
				? { ...scene, floor: Math.max(floor, scene.floor ?? floor) }
				: scene,
		);
	}
}

const isSolid = ({ style: { bevel } }: VisioShape): boolean => !!bevel;
const needsSolids = (shape: VisioShape): boolean =>
	isSolid(shape) ||
	!!shape.style.rotation3d ||
	!!shape.style.glow ||
	shape.children.some(needsSolids);
/** Whether any page has a shape that needs `loadVisioSolids`. */
export const hasVisioSolids = (document: VisioDocument): boolean =>
	document.pages.some((page) => page.shapes.some(needsSolids));

/** What the solids of the pages drawn together may cost (`solidBudget`); nothing before they load. */
export const visioSolidBudget = (pages: readonly VisioPage[]): SolidBudget =>
	draw?.solidBudget(pages) ?? ({} as SolidBudget);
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
