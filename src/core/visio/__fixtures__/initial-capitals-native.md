# Where a word starts for initial capitals

`Char.Case` 2 draws a capital where a word starts. Visio 16 starts one at the beginning of the text and
after these characters only (`src/core/visio/text-case.ts`):

- tabs, line and paragraph breaks, the space, U+00A0, U+2000 to U+200B, U+202F, U+205F and U+3000, but
  not U+1680, U+200C or U+200D;
- the soft hyphen and the hyphen-minus, but no other hyphen, dash or minus sign;
- `!`, `?`, `|` and `}`, and the full-width forms of these and of the hyphen-minus.

It starts none after a full stop, comma, colon, slash, opening or other closing bracket, any quotation mark or
apostrophe, `_`, a digit, a combining accent or a letter of any script. A letter without a capital of one
letter stays as it is. The text after a field starts a word too (`text-case.test.ts`).

`initial-capitals-native.vsdx` is generated and contains no third-party content. `initial-capitals-native.json`
holds the letters of each page as the PDF that Visio 16.0 exports shows them, in the order of the text
(`scripts/office/visio/record-visio-text-lines.ps1`). A line break within a paragraph (U+2028) was not
compared. Only output was measured; no Visio binary was inspected.
