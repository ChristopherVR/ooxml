/**
 * How far a text body is turned inside its shape, for the slides and the headless SVG and PDF
 * exports alike.
 *
 * @module text-body-rotation
 */
import type { PptxElement } from '../types/elements';
import { hasTextProperties } from '../types/type-guards';

const angle = (value: unknown): number =>
	typeof value === 'number' && Number.isFinite(value) ? value : 0;

/**
 * The turn of the text body about the centre of its shape, in degrees clockwise: `a:bodyPr/@rot`,
 * and with `@upright` the shape's own angle taken back. 0 for a text body that is not turned.
 */
export function textBodyTurnDegrees(element: PptxElement): number {
	if (!hasTextProperties(element)) return 0;
	const { textBodyRotation, upright } = element.textStyle ?? {};
	return angle(textBodyRotation) - (upright === true ? angle(element.rotation) : 0);
}
