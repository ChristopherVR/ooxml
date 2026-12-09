import type { LayoutFloatBox, LayoutPageBox } from "./result";

/** Where a picture that rises above its own paragraph was first placed, by `blockId:index`. */
export type RaisedFloatPins = Map<
  string,
  { pageIndex: number; yPx: number; originYPx: number }
>;

/**
 * Keeps a wrapped picture that rises above its own paragraph (`wp:positionV` from the paragraph,
 * negative offset) where its anchor first placed it. Such a picture reaches the text laid out
 * before its anchor: when that text moves down around it, the anchor moves down with it, but Word
 * does not move the picture again (4020: a header picture 51.4 pt above its paragraph overlaps the
 * table before it; Word leaves it at 19 pt, where ooxml followed the anchor down to 85 pt and the
 * body with it; R-ancre-negative). A later pass that moves the anchor up, to another page, or
 * further down than the picture reaches, places the picture again.
 */
export function pinRaisedFloats(
  pages: readonly LayoutPageBox[],
  pins: RaisedFloatPins,
): Map<string, number> {
  const shifts = new Map<string, number>();
  for (const page of pages)
    for (const float of page.floats ?? []) {
      const rel = float.relativeFromV;
      if (
        (rel !== undefined && rel !== "paragraph") ||
        float.yPx >= float.originYPx - 1e-6
      )
        continue;
      const key = `${float.blockId}:${float.index}`;
      const pin = pins.get(key);
      // The picture pushes the text before its anchor by its own height at most: an anchor
      // that moved further was moved by something else (3046: top-and-bottom pictures higher
      // on the page), and the picture follows it.
      const reach = float.heightPx + (float.wrapVerticalPx?.bottom ?? 0) + 1e-6;
      const moved = pin ? float.originYPx - pin.originYPx : 0;
      if (
        pin &&
        pin.pageIndex === page.index &&
        moved > 1e-6 &&
        moved <= reach
      ) {
        shifts.set(key, pin.yPx - float.yPx);
        float.yPx = pin.yPx;
        float.originYPx = pin.originYPx;
      } else
        pins.set(key, {
          pageIndex: page.index,
          yPx: float.yPx,
          originYPx: float.originYPx,
        });
    }
  return shifts;
}

/** Moves the pictures a header or footer pinned (`pinRaisedFloats`) once it is placed on a page. */
export function shiftPinnedFloats(
  floats: readonly LayoutFloatBox[] | undefined,
  shifts: ReadonlyMap<string, number> | undefined,
): void {
  if (!floats || !shifts?.size) return;
  for (const float of floats) {
    const shift = shifts.get(`${float.blockId}:${float.index}`);
    if (shift === undefined) continue;
    float.yPx += shift;
    float.originYPx += shift;
  }
}
