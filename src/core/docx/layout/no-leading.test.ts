import { describe, expect, it } from "vitest";
import { createDocument, type DocumentModel } from "../index";
import { readCompatibilitySettings } from "../compatibility";
import { parseXml } from "../xml";
import { layoutDocumentModel } from "./layout";
import type { TextMeasurer } from "./measure";

// Times New Roman as Word lays it out: 2355/2048 em, of which 87 units of leading above the ascent.
const measurer: TextMeasurer = {
  widthOf: (text, font) => text.length * font.sizePx * 0.5,
  lineHeightOf: (font) => (font.sizePx * 2355) / 2048,
  ascentOf: (font) => (font.sizePx * (1825 + 87)) / 2048,
};
const lineHeights = (extra: Partial<DocumentModel>) => {
  const doc = createDocument();
  doc.blocks = [
    {
      type: "paragraph",
      id: "p",
      runs: [{ text: "one\ntwo", fontFamily: "Times New Roman", fontSize: 12 }],
    },
  ];
  Object.assign(doc, extra);
  const page = layoutDocumentModel(doc, measurer).pages[0]!;
  const block = page.columns[0]!.blocks[0] as unknown as {
    lines: { heightPx: number }[];
  };
  return block.lines.map((line) => +(line.heightPx * 0.75).toFixed(2));
};

describe("w:compat/w:noLeading", () => {
  it("is read from the compatibility settings", () => {
    const compat = parseXml(
      '<w:compat xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:noLeading/></w:compat>',
    );
    expect(
      readCompatibilitySettings(compat.documentElement as never).noLeading,
    ).toBe(true);
  });

  // Word 16, M-128 (mode 11, Times New Roman 12 pt): 13.29 pt lines (1825 + 443 units), not 13.80.
  // (The default document's 1.08 line spacing scales both.)
  it("drops the font leading from each line in the legacy modes", () => {
    const [normal] = lineHeights({});
    const without = +((normal! * 2268) / 2355).toFixed(2);
    expect(lineHeights({ noLeading: true, compatibilityMode: 11 })).toEqual([
      without,
      without,
    ]);
    expect(lineHeights({ noLeading: true })).toEqual([without, without]);
  });

  it("is ignored in compatibility mode 15", () => {
    expect(lineHeights({ noLeading: true, compatibilityMode: 15 })).toEqual(
      lineHeights({}),
    );
  });
});
