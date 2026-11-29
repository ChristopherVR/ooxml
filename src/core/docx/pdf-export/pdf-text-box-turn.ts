/**
 * A text box turned by its shape's own rotation (`a:xfrm/@rot`), for the Word PDF export. Word
 * turns the box and its text together about the box's centre; at 90, 180 and 270 degrees its PDF
 * has real text, at other angles outlines. Real turned text is drawn at every angle here: the same
 * picture, still extractable. Kept apart from `pdf-drawings.ts` and loaded only for such a box.
 * DOM-free.
 */
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { DocxPdfPicture } from './pdf-pictures';

/** The turn by `degrees` clockwise about (`cx`, `cy`), as `cm` operands in a y-down page. */
function turnMatrix(
	degrees: number,
	cx: number,
	cy: number,
): [number, number, number, number, number, number] {
	const radians = (degrees * Math.PI) / 180;
	// Rounded, so a quarter turn is exact and its text is not written at a sliver of an angle.
	const c = Math.round(Math.cos(radians) * 1e9) / 1e9;
	const s = Math.round(Math.sin(radians) * 1e9) / 1e9;
	return [c, s, -s, c, cx - c * cx + s * cy, cy - s * cx - c * cy];
}

/**
 * Turns what `page` draws next by the shape's rotation about the shape's centre at (`x`, `y`),
 * and returns the same turn for a point (nothing for a shape that is not turned): `map` (text-box coordinates to the unturned page)
 * followed by it.
 */
export function turnTextBox(
	page: PdfVectorPage,
	object: DocxPdfPicture,
	x: number,
	y: number,
	map: (x: number, y: number) => [number, number],
): ((x: number, y: number) => [number, number]) | undefined {
	if (!object.chart?.rotation) return undefined;
	const matrix = turnMatrix(object.chart.rotation, x + object.widthPx / 2, y + object.heightPx / 2);
	page.concat(matrix);
	const [a, b, c, d, e, f] = matrix;
	return (px, py) => {
		const [mx, my] = map(px, py);
		return [a * mx + c * my + e, b * mx + d * my + f];
	};
}
