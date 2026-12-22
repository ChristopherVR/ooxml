/**
 * Adjust handles in the units of the public object model: a length as a fraction of the shape and
 * an angle in degrees, over the guide values a file stores.
 */
import type { PptxElement } from '../../../index';
import { applyShapeAdjustments, shapeAdjustments } from '../../tools/adjustment-tools';

/** The guides that are angles, by preset (`presetShapeDefinitions`, ECMA-376 Part 1). */
const ANGLES: Readonly<Record<string, readonly string[]>> = {
	arc: ['adj1', 'adj2'],
	blockArc: ['adj1', 'adj2'],
	chord: ['adj1', 'adj2'],
	pie: ['adj1', 'adj2'],
	circularArrow: ['adj2', 'adj3', 'adj4'],
	leftCircularArrow: ['adj2', 'adj3', 'adj4'],
	leftRightCircularArrow: ['adj2', 'adj3', 'adj4'],
	mathNotEqual: ['adj2'],
};

const FRACTION = 100_000;
const DEGREE = 60_000;

const unitOf = (element: PptxElement, name: string) => {
	const type = (element as { shapeType?: string }).shapeType ?? '';
	return Object.hasOwn(ANGLES, type) && ANGLES[type]?.includes(name) ? DEGREE : FRACTION;
};

export const adjustmentValues = (element: PptxElement): number[] =>
	shapeAdjustments(element).map(({ name, value }) => value / unitOf(element, name));

export function setAdjustment(element: PptxElement, index: number, value: number): void {
	const name = shapeAdjustments(element)[index]?.name;
	if (name === undefined) throw new Error(`The shape has no adjustment ${index}`);
	applyShapeAdjustments(element, { [name]: Math.round(value * unitOf(element, name)) });
}
