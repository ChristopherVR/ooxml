// What a shape may ask of its painter: read from a file, or sent by a co-author, it can hold any
// value.
import type { PictureTile } from './shape-model';

/** A smaller tile is no picture, only work for the painter. */
const MIN_TILE_PX = 1;
const MAX_TILE_PX = 100_000;

/** A tile that can be painted, or undefined: a co-author can send any value. */
export function pictureTile(value: PictureTile): PictureTile | undefined {
	const { xPx, yPx, widthPx, heightPx } = value;
	const sides = [widthPx, heightPx].every(
		(side) => Number.isFinite(side) && side >= MIN_TILE_PX && side <= MAX_TILE_PX,
	);
	const placed = [xPx, yPx].every(
		(offset) => Number.isFinite(offset) && Math.abs(offset) <= MAX_TILE_PX,
	);
	return sides && placed ? { xPx, yPx, widthPx, heightPx } : undefined;
}

/** More text than any legacy WordArt holds, which is measured line by line; a longer one is not drawn. */
export const MAX_TEXT_PATH_CHARS = 4096;
export const MAX_TEXT_PATH_LINES = 64;
