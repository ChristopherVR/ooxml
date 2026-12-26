// The one place the edit area wires in its sibling modules (number formats and formulas), so a
// signature change there touches a single file here. It names the modules and not the formula barrel,
// which would bring the calculation engine into every entry that edits a cell (`xlsx/links` never
// calculates); the few edits that start an engine import `createCalcEngine` themselves.
export {
	dateToSerial,
	formatValue,
	isDateFormat,
	parseCellInput,
	serialToDate,
} from '../numfmt/index';
export { isSpilledCell } from '../cells';
export { deleteSheetInFormula, moveReferencesInFormula } from '../formula/move';
export { renameTableInFormula } from '../formula/table-refs';
export { tokenize } from '../formula/tokenizer';
export {
	formatRefSpec,
	renameSheetInFormula,
	shiftFormula,
	translateFormula,
} from '../formula/transform';
export { aggregate } from '../formula/functions/aggregate';
export { ErrorSignal, type Scalar } from '../formula/values';
export type {
	CalcEngine,
	CalculationProgress,
	CalculationStop,
	CellPosition,
	RefSpec,
	ShiftSpec,
	SpilledCell,
	Token,
} from '../formula/index';
