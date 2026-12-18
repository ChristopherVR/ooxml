// The picture an empty picture content control shows: 200 pixels square, as Word 16 inserts it, a
// plain frame with a landscape drawn here.
import { encodePng } from '../../drawingml/raster-encode';
import type { InlineImage } from '../inline-model';

/** Word's size for the control: 1905000 EMU. */
const SIZE = 200;

/** The empty control's picture, stored at `partName`. */
export const placeholderPicture = (partName: string): InlineImage => ({
	relId: '',
	partName,
	contentType: 'image/png',
	widthPx: SIZE,
	heightPx: SIZE,
});

export function placeholderPicturePng(): Uint8Array {
	const rgb = new Uint8Array(SIZE * SIZE * 3);
	const paint = (x: number, y: number, r: number, g: number, b: number) =>
		rgb.set([r, g, b], (y * SIZE + x) * 3);
	for (let y = 0; y < SIZE; y++)
		for (let x = 0; x < SIZE; x++) {
			const edge = Math.min(x, y, SIZE - 1 - x, SIZE - 1 - y);
			const frame = x >= 60 && x < 140 && y >= 70 && y < 130;
			const inFrame = x >= 64 && x < 136 && y >= 74 && y < 126;
			const hill = inFrame && (y - 92 > Math.abs(x - 112) || y - 104 > Math.abs(x - 84));
			const sun = inFrame && (x - 78) ** 2 + (y - 87) ** 2 < 36;
			if (edge < 1) paint(x, y, 160, 160, 160);
			else if (hill || sun || (frame && !inFrame)) paint(x, y, 110, 110, 110);
			else paint(x, y, 242, 242, 242);
		}
	return encodePng(SIZE, SIZE, rgb);
}
