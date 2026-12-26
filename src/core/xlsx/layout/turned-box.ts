// The anchor of a turned worksheet shape. Excel saves the anchor of a shape, text box, connector or
// group turned within 45 degrees of a quarter turn with the width and height swapped about the
// centre: the box the shape seems to fill, not the one it has before it is turned. The model holds
// that anchor, so every reader of a shape's anchor goes through this module. Pictures are not
// treated so, because no Excel measurement of theirs is recorded.
import type { DrawingAnchor, DrawingObject, Worksheet } from '../model';
import { EMU_PER_PIXEL } from '../../units/constants';
import { anchorToPixelBox, pixelBoxToAnchor, type PixelBox } from './anchors';
import { createGridMetrics, type GridMetrics } from './metrics';
import { onPlane } from './right-to-left';

/** Whether a turn of 45 to 135 or 225 to 315 degrees swaps the sides of the anchor. */
export function swapsAnchorSides(degrees: number | undefined): boolean {
	const turn = (((degrees ?? 0) % 180) + 180) % 180;
	return turn >= 45 && turn < 135;
}

/**
 * The box of a shape before it is turned, from the box of its anchor, and just as well the box of
 * the anchor from the shape's own.
 */
export function turnedBox<T extends PixelBox>(box: T, degrees: number | undefined): T {
	if (!swapsAnchorSides(degrees)) return box;
	const { x, y, w, h } = box;
	return { ...box, x: x + (w - h) / 2, y: y + (h - w) / 2, w: h, h: w };
}

/** The anchor for a shape's box before it is turned; it cannot start above or before the sheet. */
export function turnedBoxToAnchor(
	sheet: Worksheet,
	box: PixelBox,
	degrees: number | undefined,
	metrics: GridMetrics,
	like?: DrawingAnchor,
): DrawingAnchor {
	const saved = turnedBox(box, degrees);
	return pixelBoxToAnchor(
		sheet,
		{ ...saved, x: onPlane(metrics, saved.x, saved.w), y: Math.max(0, saved.y) },
		metrics,
		like,
	);
}

/** The anchor of a shape whose turn changes `from` one angle `to` another, about its centre. */
export function reanchorTurned(
	sheet: Worksheet,
	anchor: DrawingAnchor,
	from: number | undefined,
	to: number | undefined,
): DrawingAnchor {
	if (swapsAnchorSides(from) === swapsAnchorSides(to)) return anchor;
	const metrics = createGridMetrics(sheet, { zoom: 100 });
	// A line without height keeps none: the widened box is only for selecting it.
	const box = turnedBox(anchorToPixelBox(sheet, anchor, metrics, 0), from);
	return turnedBoxToAnchor(sheet, box, to, metrics, anchor);
}

/**
 * Earlier releases of this library saved a turned shape with the sides of its anchor as they are
 * before the turn. The size in the shape's own transform tells such an anchor from Excel's; it is
 * read as the anchor Excel would have saved, so the shape keeps its proportions.
 */
export function repairTurnedAnchors(
	sheet: Worksheet,
	drawings: readonly DrawingObject[] = sheet.drawings,
): void {
	let metrics: GridMetrics | undefined;
	for (const drawing of drawings) {
		const shape = drawing.kind === 'unsupported' ? drawing.shape : undefined;
		if (!shape || !swapsAnchorSides(shape.rotation)) continue;
		const { width, height } = shape.frame;
		if (!(width > 0 || height > 0)) continue;
		metrics ??= createGridMetrics(sheet, { zoom: 100 });
		const box = anchorToPixelBox(sheet, drawing.anchor, metrics, 0);
		const off = (w: number, h: number) =>
			Math.abs(width / EMU_PER_PIXEL - w) + Math.abs(height / EMU_PER_PIXEL - h);
		// Only a clear match counts: cells may have been resized since the shape was measured.
		if (off(box.w, box.h) * 2 < off(box.h, box.w))
			drawing.anchor = turnedBoxToAnchor(sheet, box, shape.rotation, metrics, drawing.anchor);
	}
}
