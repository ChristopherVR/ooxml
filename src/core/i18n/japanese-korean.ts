// `ooxml-core/i18n/japanese-korean`: the shared Japanese and Korean UI strings (File > Options,
// Picture Format and SmartArt). The entries that hold the other languages (`i18n`, `diagram/ui`) are
// on every page's first download, so these two languages have an entry of their own, which only a
// product's Japanese and Korean dictionaries import. Terms checked against Microsoft's published
// Japanese and Korean terms, 2026-12-24 (docs/shared/japanese-korean-terms.md); not read by a
// native speaker.
export { jaOptionStrings, koOptionStrings } from './option-strings-ja-ko';
export { pictureFormatStringsJaKo } from './picture-format-strings-ja-ko';
export { DIAGRAM_UI_STRINGS_JA, DIAGRAM_UI_STRINGS_KO } from '../diagram/strings/ja-ko';
