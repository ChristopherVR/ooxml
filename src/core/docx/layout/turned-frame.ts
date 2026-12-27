// A drawing on its side (turned by 45 up to 135 degrees, or by 225 up to 315) takes the room of its
// frame turned a quarter about its centre: Word 16 aligns that frame, puts the text around it and
// keeps it on the page. The position in the file is that of the frame before the turn.
import type { FloatFrames, FloatPlacement } from './floats';
import type { LayoutFloat } from './input';

interface Frame {
	xPx: number;
	yPx: number;
	widthPx: number;
	heightPx: number;
}

/** `frame` turned a quarter about its centre. */
export function quarterTurned<T extends Frame>(frame: T): T {
	const { xPx, yPx, widthPx, heightPx } = frame;
	const shift = (widthPx - heightPx) / 2;
	return {
		...frame,
		...{ xPx: xPx + shift, yPx: yPx - shift, widthPx: heightPx, heightPx: widthPx },
	};
}

/** The frame a placed drawing takes room with, which is not the one that is drawn when it is on its side. */
export const roomOf = <T extends Frame & { onSide?: true }>(box: T): T =>
	box.onSide ? quarterTurned(box) : box;

/** `float` with the frame it takes room with, when it is on its side by `degrees`. */
export function turnedFloat(float: LayoutFloat, degrees = 0): LayoutFloat {
	const turn = ((degrees % 180) + 180) % 180;
	const { relativeSize, offsetXPercent, offsetYPercent } = float;
	if (!(turn >= 45 && turn < 135)) return float;
	if (relativeSize || offsetXPercent !== undefined || offsetYPercent !== undefined) return float;
	const { xPx, yPx, widthPx, heightPx } = quarterTurned({
		...float,
		...{ xPx: float.offsetXPx ?? 0, yPx: float.offsetYPx ?? 0 },
	});
	return {
		...float,
		...{ widthPx, heightPx, turned: true },
		...(!float.alignH && { offsetXPx: xPx }),
		...(!float.alignV && { offsetYPx: yPx }),
	};
}

/**
 * Keeps a drawing with text around it in the body where Word 16 does: one on its side on the paper,
 * and in compatibility mode 15 any that is placed from its paragraph below the top margin.
 */
export function holdOnPage(
	{ turned, wrap, relativeFromV, effectExtentPx }: LayoutFloat,
	position: FloatPlacement,
	{ page, marginV }: FloatFrames,
	mode15: boolean | undefined,
): FloatPlacement {
	if (!wrap || wrap === 'none') return position;
	const right = page.start + page.size - position.widthPx;
	if (turned) position.xPx = Math.max(page.start, Math.min(position.xPx, right));
	if (mode15 && (!relativeFromV || relativeFromV === 'paragraph' || relativeFromV === 'line'))
		position.yPx = Math.max(position.yPx, marginV.start + (effectExtentPx?.top ?? 0));
	return position;
}
