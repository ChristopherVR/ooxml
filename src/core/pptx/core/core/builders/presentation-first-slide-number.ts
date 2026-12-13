/**
 * `p:presentation/@firstSlideNum` (ECMA-376 §19.2.1.26, an `xsd:int`) on save.
 *
 * @module presentation-first-slide-number
 */
import type { XmlObject } from '../../types';

const XSD_INT_MIN = -2_147_483_648;
const XSD_INT_MAX = 2_147_483_647;

/**
 * Write or remove `p:presentation/@firstSlideNum`. `null` removes the
 * attribute, so the deck falls back to the schema default of 1. A value that
 * is not a whole number in the `xsd:int` range is ignored rather than written,
 * since PowerPoint would reject the file; `undefined` leaves the loaded value.
 */
export function applyFirstSlideNumber(
	presentation: XmlObject,
	value: number | null | undefined,
): void {
	if (value === null) {
		delete presentation['@_firstSlideNum'];
		return;
	}
	if (value === undefined || !Number.isInteger(value)) {
		return;
	}
	if (value < XSD_INT_MIN || value > XSD_INT_MAX) {
		return;
	}
	presentation['@_firstSlideNum'] = String(value);
}
