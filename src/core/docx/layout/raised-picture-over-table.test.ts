import { describe, expect, it } from "vitest";
import { layoutDocument } from "./layout";
import type { LayoutBlock, LayoutFloat, LayoutTable } from "./input";
import type { TextMeasurer } from "./measure";
import { pinRaisedFloats, type RaisedFloatPins } from "./raised-float-pins";
import type { LayoutPageBox } from "./result";

const measurer: TextMeasurer = {
  widthOf: (text) => text.length * 10,
  lineHeightOf: () => 20,
};
const page = {
  widthPx: 800,
  heightPx: 1000,
  marginTopPx: 100,
  marginRightPx: 100,
  marginBottomPx: 100,
  marginLeftPx: 100,
};
const table = (widthPx: number): LayoutTable => ({
  kind: "table",
  id: "t",
  widthPx,
  rows: [
    {
      cells: [
        {
          paragraphs: [
            { kind: "paragraph", id: "c", runs: [{ text: "cell" }] },
          ],
          widthPx,
        },
      ],
    },
  ],
});
// A square picture 60 px above the top of the paragraph after the table: it rises over the table.
const picture: LayoutFloat = {
  partName: "word/media/a.png",
  contentType: "image/png",
  widthPx: 100,
  heightPx: 150,
  relativeFromH: "margin",
  offsetXPx: 10,
  relativeFromV: "paragraph",
  offsetYPx: -60,
  wrap: "square",
  wrapText: "bothSides",
  wrapSidesPx: { left: 0, right: 0 },
};
const layout = (widthPx: number) => {
  const blocks: LayoutBlock[] = [
    table(widthPx),
    { kind: "paragraph", id: "p", runs: [{ text: "a" }], floats: [picture] },
  ];
  const first = layoutDocument({ sections: [{ page, blocks }] }, measurer)
    .pages[0]!;
  const tableBox = first.columns[0]!.blocks.find(
    (block) => block.blockId === "t",
  )!;
  return { table: tableBox, picture: first.floats![0]! };
};

describe("a picture that rises from its paragraph over the table before it", () => {
  // R-ancre-negative N2, 4020's header: Word leaves a narrow table at its place, beside the
  // picture, and the picture where its paragraph first put it.
  it("leaves a narrow table at its place, beside the picture", () => {
    const { table: box, picture: float } = layout(200);
    expect(box.yPx).toBeCloseTo(0);
    expect(float.yPx).toBeCloseTo(100 + 20 - 60);
  });
  // N3: a full-width table goes under the picture; the picture does not follow its paragraph down.
  it("moves a full-width table under the picture, which keeps its first place", () => {
    const { table: box, picture: float } = layout(600);
    expect(float.yPx).toBeCloseTo(100 + 20 - 60);
    expect(box.yPx).toBeCloseTo(100 + 20 - 60 + 150 - 100);
  });
});

describe("pinRaisedFloats", () => {
  const pageWith = (originYPx: number) =>
    ({
      index: 0,
      floats: [
        {
          blockId: "p",
          index: 0,
          relativeFromV: "paragraph",
          originYPx,
          yPx: originYPx - 60,
          heightPx: 150,
        },
      ],
    }) as unknown as LayoutPageBox;
  it("keeps the first place when the anchor moved within the picture's reach", () => {
    const pins: RaisedFloatPins = new Map();
    pinRaisedFloats([pageWith(200)], pins);
    const later = pageWith(300);
    pinRaisedFloats([later], pins);
    expect(later.floats![0]!.yPx).toBe(140);
  });
  // 3046: top-and-bottom pictures higher on the page moved the anchor 494 pt down.
  it("follows an anchor moved further than the picture reaches", () => {
    const pins: RaisedFloatPins = new Map();
    pinRaisedFloats([pageWith(200)], pins);
    const later = pageWith(700);
    pinRaisedFloats([later], pins);
    expect(later.floats![0]!.yPx).toBe(640);
  });
});
