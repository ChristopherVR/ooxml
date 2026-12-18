// The larger parts of the Excel object model for `excelVbaHost` (`ooxml-core/vba/run/excel`):
// the worksheet functions that run through the workbook's formula engine, the whole of
// `Range.Interior` and `Range.Characters(...).Font`. They live in their own entry so that the Word, PowerPoint and Visio hosts,
// which share `ooxml-core/vba/run`, do not pay for them.
import type { ExcelHostExtras } from '../excel-extras';
import { charactersExtras } from './characters';
import { functionExtras } from './functions';
import { interiorExtras } from './interior-access';

export const excelHostExtras: ExcelHostExtras = {
	characters: charactersExtras,
	functions: functionExtras,
	interior: interiorExtras,
};
export type { ExcelHostExtras } from '../excel-extras';
