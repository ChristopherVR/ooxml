// OpenDocument Spreadsheet (.ods and flat .fods) reading and .ods writing for the shared xlsx
// workbook model. A separate subpath (`ooxml-core/xlsx/ods`) that `xlsx/load` imports on first use,
// so the main entries carry none of it. See `docs/xlsx/dev/ods.md`.
export { loadFlatOds, loadOds } from './read';
export { saveOds, type SaveOdsOptions } from './write';
export { openFormulaToExcel } from './formula-read';
export { excelToOpenFormula } from './formula-write';
export { isOdsMime, ODS_MIME } from './odf';
